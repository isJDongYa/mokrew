/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { optionalField, omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type {
  OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship,
  OoxmlXmlElement,
} from '@mokrew/document/opc/ooxml/index';
import { xlsxImageIssue } from './mediaResources.js';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { officePackageFromArchive } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseWordChartContent } from './chartContent.js';
import { pivotControlDrawings } from './pivotControlHosts.js';
import { drawingObjectProperties, readWorksheetAnchorSource, readWorksheetCrop, readWorksheetDrawingRotation, readWorksheetShapeTree, worksheetDrawingObject } from './worksheetDrawingSource.js';
import { drawingChoice,readDrawingExtension } from './drawingExtensions.js';
import { readXlsxChartStyles } from './chartSourceStyles.js';
import { readChartShapes } from './chartDrawing.js';
import { controlChoice, listWindow, visibleControlChoice, visibleVmlControls } from '../compatibility/controlHosts.js';
import { readXlsxWorksheetControls } from './worksheetFormControls.js';
import { cameraChoice,readWorksheetCamera } from './cameraDrawing.js';
import { worksheetDrawingTheme } from './theme.js';
import { readXlsxDrawingIdentity } from './objectIdentity.js';

const EMU_PER_PIXEL = 9_525;

const drawingType = 'application/vnd.openxmlformats-officedocument.drawing+xml';

const drawingRelationships = new Set(['chart','customXml','diagramColors','diagramData','diagramLayout',
    'diagramQuickStyle','hyperlink','image']);
export function* xlsxDrawingDiagnostics(source: {
    parts: readonly {path:string;contentType?:string}[];
    relationships: readonly {source:string;type:string;id:string}[];
}) {
    const paths = new Set(source.parts.filter(part => part.contentType?.toLowerCase() === drawingType).map(part => part.path));
    if (!paths.size) return;
    for (const link of source.relationships) {
        if (!paths.has(link.source)) continue;
        const type = /^(?:http:\/\/purl\.oclc\.org\/ooxml\/officeDocument|http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006)\/relationships\/(.+)$/u.exec(link.type)?.[1];
        if (!type || drawingRelationships.has(type)) continue;
        // Diagnose original out-of-profile relationships without deleting a
        // producer's attachment when the user just updates an unrelated cell.
        yield Object.freeze({partPath:link.source, relationshipId:link.id, code:'XLSX_DRAWING_RELATIONSHIP',
            message:'绘图部件关系 ' + link.id + ' 的类型 ' + type + ' 不在 ECMA-376 §12.3.8 允许的关系中，已保留原始关系。'});
    }
}

// §12.3.8 applies to the drawing part itself. A missing image relationship
// inside a picture remains a local diagnostic so other cells can be edited.
export function collectXlsxDrawingOwners(model: OoxmlPackageModel, {parts,profile}: Pick<import('./spreadsheetTypes.js').XlsxPackageInspection,'parts'|'profile'>, entries: Map<string, Uint8Array>) {
    const sheets = new Map(parts.sheets.map(sheet => [sheet.partPath,sheet.kind]));
    const owners = new Map<string, Map<string,string>>();
    const targets = new Set<string>();
    for (const {sourcePart,relationships} of model.relationshipSets) {
        for (const link of relationships) {
            if (link.type !== OOXML_NAMESPACE.relationshipAttributes + '/drawing'
                && link.type !== OOXML_NAMESPACE.strictRelationshipAttributes + '/drawing') continue;
            const target = link.resolvedTarget;
            if (!['worksheet','chartSheet','dialogSheet'].includes(sheets.get(sourcePart) ?? '') || link.targetMode !== 'Internal'
                || link.type !== profile.documentRelationships + '/drawing' || !entries.has(target)
                || ooxmlContentTypeForPart(model.contentTypes,target)?.toLowerCase() !== drawingType)
                throw new Error('Invalid XLSX drawing relationship: ' + sourcePart + '#' + link.id);
            const source = owners.get(sourcePart) ?? new Map<string,string>();
            if (source.size && ![...source.values()].includes(target))
                throw new Error('Multiple XLSX drawing parts for ' + sourcePart);
            source.set(link.id,target);
            owners.set(sourcePart,source);
            targets.add(target);
        }
    }
    for (const {partPath,kind,relationshipId} of parts.sheets) {
        // §12.3.7 explicitly allows a dialog sheet to own a drawing too.
        if (kind !== 'chartSheet' && kind !== 'dialogSheet') continue;
        const doc = processMarkupCompatibility(inspectXlsxPartTree(entries,partPath), SUPPORTED_XLSX_NAMESPACES);
        const root = firstOoxmlElement(doc,profile.spreadsheetml,kind === 'chartSheet' ? 'chartsheet' : 'dialogsheet');
        if (!root) throw new Error('Invalid XLSX drawing owner: ' + partPath);
        const refs = childOoxmlElements(root,profile.spreadsheetml).filter(n => ['drawing','drawingHF'].includes(n.name.localName));
        validateXlsxDrawingOwners(owners,partPath,refs.map(n=>getOoxmlAttribute(n,profile.relationshipAttributes,'id')));
        const context = {stableSheetId:relationshipId, worksheetPart:partPath, spreadsheetNamespace:profile.spreadsheetml,
            relationshipAttributeNamespace:profile.relationshipAttributes, documentRelationshipNamespace:profile.documentRelationships};
        for (const node of refs) parseXlsxWorksheetDrawings(entries,root,context,node.name.localName);
    }
    for (const path of entries.keys()) {
        if (path !== '[Content_Types].xml' && !targets.has(path)
            && ooxmlContentTypeForPart(model.contentTypes,path)?.toLowerCase() === drawingType)
            throw new Error('Unreferenced XLSX drawing part: ' + path);
    }
    return owners;
}

export function validateXlsxDrawingOwners(owners: Map<string, Map<string,string>>, partPath: string, ids: (string|undefined)[]) {
    const links = owners.get(partPath);
    if (ids.some(id => !id || !links?.has(id)) || (links && [...links.keys()].some(id => !ids.includes(id))))
        throw new Error('Unbound XLSX drawing relationship: ' + partPath);
}

export type DrawingContext = {
    stableSheetId:string; worksheetPart:string; spreadsheetNamespace:string;
    relationshipAttributeNamespace:string; documentRelationshipNamespace:string;
    theme?: ReturnType<typeof import('./theme.js').parseXlsxThemeModel>;
    formControls?: ReturnType<typeof readXlsxWorksheetControls>;
    controlGrid?: () => ReturnType<typeof import('@mokrew/document/sheet-layout').sheetAxes>;
};
export function readXlsxWorksheetBackground(entries: OoxmlArchiveEntries, worksheetRoot: OoxmlXmlElement, context: DrawingContext) {
    const picture = firstOoxmlElement(worksheetRoot, context.spreadsheetNamespace, 'picture');
    if (!picture) return;
    const id = getOoxmlAttribute(picture, context.relationshipAttributeNamespace, 'id');
    if (!id?.trim()) throw new Error('XLSX worksheet picture relationship id is required');
    const model = readXlsxPackageGraph(entries);
    const resource = imageResource(entries, model, relationshipById(model, context.worksheetPart, id), id, context);
    return Object.freeze({ id: context.stableSheetId + ':background', ...resource });
}

export function parseXlsxWorksheetDrawings(entries: OoxmlArchiveEntries, worksheetRoot: OoxmlXmlElement | undefined, context: DrawingContext, role = 'drawing') {
    const paper = role === 'drawingHF';
    if (!worksheetRoot) throw new Error('Missing XLSX drawing worksheet');
    const references = childOoxmlElements(worksheetRoot, context.spreadsheetNamespace, role);
    if (references.length > 1)
        throw new Error('Duplicate XLSX worksheet drawing reference');
    if (!references[0])
        return Object.freeze([]);
    const relationshipId = getOoxmlAttribute(references[0], context.relationshipAttributeNamespace, 'id');
    if (!relationshipId)
        throw new Error('XLSX worksheet drawing relationship id is required');
    const packageModel = readXlsxPackageGraph(entries);
    const relationship = relationshipById(packageModel, context.worksheetPart, relationshipId);
    // A number of producers leave an unresolved drawing reference in otherwise
    // readable worksheet XML. It remains package-owned opaque content until a
    // relationship declares a DrawingML part that this parser can validate.
    if (!relationship)
        return Object.freeze([]);
    if (relationship.targetMode !== 'Internal'
        || relationship.type !== `${context.documentRelationshipNamespace}/drawing`)
        throw new Error(`XLSX worksheet drawing relationship is invalid: ${relationshipId}`);
    const partPath = relationship.resolvedTarget;
    if (ooxmlContentTypeForPart(packageModel.contentTypes, partPath)?.toLowerCase() !== drawingType)
        throw new Error(`XLSX drawing content type is invalid: ${partPath}`);
    const expectedNamespace = context.spreadsheetNamespace === OOXML_NAMESPACE.strictSpreadsheetml
        ? OOXML_NAMESPACE.strictSpreadsheetDrawing : OOXML_NAMESPACE.spreadsheetDrawing;
    const document = inspectXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== expectedNamespace || root.name.localName !== 'wsDr')
        throw new Error(`XLSX spreadsheet drawing root is invalid: ${partPath}`);
    const drawingRelationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === partPath)?.relationships ?? [];
    const controls = paper ? new Map<string, import('./worksheetFormControls.js').WorksheetControl>() : context.formControls ?? readXlsxWorksheetControls(entries,worksheetRoot,context,packageModel);
    const objects = !paper && firstOoxmlElement(worksheetRoot,context.spreadsheetNamespace,'oleObjects');
    const attachments = new Map((objects ? childOoxmlElements(objects, context.spreadsheetNamespace, 'oleObject') : []).flatMap(object=>{
        if (getOoxmlAttribute(object,'','progId') !== 'Package' || getOoxmlAttribute(object,'','link')) return [];
        const id = getOoxmlAttribute(object,'','shapeId');
        const ref = getOoxmlAttribute(object,context.relationshipAttributeNamespace,'id');
        const relationship = packageModel.relationshipSets.find(set=>set.sourcePart===context.worksheetPart)?.relationships.find(item=>item.id===ref);
        if(!id || relationship?.type!==context.documentRelationshipNamespace+'/oleObject'
            || relationship.targetMode!=='Internal' || !entries.has(relationship.resolvedTarget)) return [];
        return [[id,relationship.resolvedTarget]];
    }));
    const pkg = { ...officePackageFromArchive(entries), readXmlPart: (path: string) => inspectXlsxPartTree(entries, path) };
    const ids = new Set<number>();
    const identities = new Set<string>();
    const identityNamespace = root.name.namespaceUri === OOXML_NAMESPACE.spreadsheetDrawing
        ? OOXML_NAMESPACE.drawingml : OOXML_NAMESPACE.strictDrawingml;
    let thumbnailBytes=0;
    const textImage=(id: string)=>{
        const rel=drawingRelationships.find(item=>item.id===id&&item.targetMode==='Internal'&&item.type===context.documentRelationshipNamespace+'/image');
        const bytes=rel&&entries.get(rel.resolvedTarget);
        const mime=rel&&ooxmlContentTypeForPart(packageModel.contentTypes, rel.resolvedTarget)?.toLowerCase();
        if(!mime||!bytes||!['image/png','image/jpeg','image/gif','image/webp'].includes(mime)||thumbnailBytes+bytes.length>4_194_304||xlsxImageIssue(bytes,mime))return;
        thumbnailBytes+=bytes.length;
        return 'data:'+mime+';base64,'+Buffer.from(bytes).toString('base64');
    };
    const theme=worksheetDrawingTheme(entries,context.theme);
    const pivotDrawings = new Map(pivotControlDrawings(root).map(item => [item.anchor,item]));
    let visibleControls: ReturnType<typeof visibleVmlControls> | undefined;
    const anchors = childOoxmlElements(root).map((owner, index) => {
        const dgm=identityNamespace===OOXML_NAMESPACE.drawingml?OOXML_NAMESPACE.diagram:OOXML_NAMESPACE.strictDiagram;
        const extension=drawingChoice(root,owner,identityNamespace,dgm);
        const formAnchor = extension?.anchor ? undefined : controlChoice(root,owner,controls);
        const anchor = extension?.anchor ?? formAnchor ?? cameraChoice(root,owner)?.anchor ?? owner;
        if (anchor.name.namespaceUri !== expectedNamespace
            || !['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'].includes(anchor.name.localName))
            throw new Error(`Unsupported XLSX spreadsheet drawing anchor: ${anchor.name.qualifiedName}`);
        const top = extension?.frame ?? worksheetDrawingObject(anchor);
        const anchorSource = readWorksheetAnchorSource(anchor);
        const carrier = itemAt(childOoxmlElements(anchor), 2);
        const alternate = carrier.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility && carrier.name.localName === 'AlternateContent';
        if (!top && !alternate) throw new Error(`Invalid XLSX drawing object: ${index}`);
        const properties = top ? drawingObjectProperties(top) : findOoxmlElements(carrier, expectedNamespace, 'cNvPr')[0];
        if (!properties)
            throw new Error(`XLSX spreadsheet drawing non-visual properties are missing: ${index}`);
        const numericId = requiredUnsigned(properties, 'id');
        // Members of a group share the drawing part's ID space. Mutually
        // exclusive AlternateContent branches may reuse their fallback IDs.
        const register = (props: OoxmlXmlElement) => {
            const value = requiredUnsigned(props, 'id');
            if (ids.has(value)) throw new Error(`Duplicate XLSX drawing id: ${value}`);
            ids.add(value);
        };
        register(properties);
        if (top?.name.localName === 'grpSp') {
            for (const nested of findOoxmlElements(top, expectedNamespace, 'cNvPr')) {
                if (nested !== properties) register(nested);
            }
        }
        const identity = readXlsxDrawingIdentity(properties, identityNamespace);
        const id = `${context.stableSheetId}:drawing:${identity ?? `${partPath}:${numericId}`}`;
        if (identities.has(id)) throw new Error(`Duplicate XLSX drawing identity: ${id}`);
        identities.add(id);
        const name = getOoxmlAttribute(properties, undefined, 'name') ?? `Drawing ${numericId}`;
        const rotation = readWorksheetDrawingRotation(top);
        const common = {
            id,
            numericId,
            ...(paper && { paperSlots: itemAt(references, 0).attributes.filter(({name,value}) =>
                !name.namespaceUri && /^[lcr][hf][oef]$/u.test(name.localName) && Number(value) === numericId
            ).map(attr => attr.name.localName) }),
            name,
            ...(rotation===undefined ? {} : {rotation}),
            ...(getOoxmlAttribute(properties, undefined, 'descr') ? { alt: getOoxmlAttribute(properties, undefined, 'descr') } : {}),
            ...(getOoxmlAttribute(properties, '', 'title') ? { title: getOoxmlAttribute(properties, '', 'title') } : {}),
            hidden: booleanAttribute(properties, 'hidden', false),
            anchor: parseAnchor(anchorSource),
            anchorSource,
            drawingPartPath: partPath,
        };
        const canvasNs=expectedNamespace===OOXML_NAMESPACE.strictSpreadsheetDrawing
            ? 'http://purl.oclc.org/ooxml/drawingml/lockedCanvas' : 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';
        const canvas=top?.name.localName==='graphicFrame'&&findOoxmlElements(top,canvasNs,'lockedCanvas')[0];
        if(canvas){
            const internalIds=new Set<number>();
            for(const item of findOoxmlElements(canvas,identityNamespace,'cNvPr')){
                const number=requiredUnsigned(item,'id');
                if(internalIds.has(number))throw new Error('Duplicate XLSX locked canvas drawing ID '+number);
                internalIds.add(number);
            }
            return Object.freeze({...common,kind:'group',lockedCanvas:true,indirectObject:true,
                tree:readWorksheetShapeTree(canvas,textImage,theme)});
        }
        if (top?.name.localName === 'grpSp') {
            const tree=readWorksheetShapeTree(top,textImage,theme);
            // A grouped image keeps the relationship scope of the original drawing part.
            // Validate the actual relationship once even when several members share it.
            const pictures=new Map<string|undefined,import('./worksheetDrawingSource.js').DrawingSourceTree['image']>();
            const resources=new Map<string, ReturnType<typeof imageResource>>();
            for(const pic of findOoxmlElements(top,expectedNamespace,'pic')){
                const props=drawingObjectProperties(pic);
                const blip=findOoxmlElements(pic,identityNamespace,'blip')[0];
                if(!props||!blip)continue;
                const embed=getOoxmlAttribute(blip,context.relationshipAttributeNamespace,'embed');
                if(!embed)continue;
                let resource=resources.get(embed);
                if(!resource){
                    resource=imageResource(entries,packageModel,
                        drawingRelationships.find(item=>item.id===embed),embed,context,'Internal');
                    resources.set(embed,resource);
                }
                pictures.set(getOoxmlAttribute(props,'','id'),{...resource,crop:readWorksheetCrop(pic)});
            }
            function attach(source: import('./worksheetDrawingSource.js').DrawingSourceTree){
                const picture = source.storage==='pic' && pictures.get(source.id);
                if (picture) source.image = picture;
                for(const child of source.children??[])attach(child);
            }
            attach(tree);
            return Object.freeze({ ...common, kind: 'group', tree });
        }
        let control=controls.get(String(numericId));
        if (control) {
            const list=control.kind==='list';
            if ((formAnchor && common.hidden) || list) {
                if (!visibleControls) {
                    const legacy=firstOoxmlElement(worksheetRoot,context.spreadsheetNamespace,'legacyDrawing');
                    const id=legacy && getOoxmlAttribute(legacy,context.relationshipAttributeNamespace,'id');
                    const rel=id ? relationshipById(packageModel,context.worksheetPart,id) : undefined;
                    const part=rel?.targetMode==='Internal' && rel.type===context.documentRelationshipNamespace+'/vmlDrawing'
                        ? rel.resolvedTarget : undefined;
                    visibleControls=visibleVmlControls(entries,part);
                }
                if (formAnchor && top && common.hidden && visibleControlChoice(owner,properties,top,control,anchorSource,visibleControls,context.controlGrid)) common.hidden=false;
                if (list && !common.hidden) {
                    const client=visibleControls.get('_x0000_s'+control.id)?.client;
                    control=omitUndefined({...control,...listWindow(control.options ?? {},client)});
                }
            }
            return Object.freeze({ ...common, kind:'control', control, ...(top ? {tree:readWorksheetShapeTree(top,textImage,theme)} : {}) });
        }
        if(extension)return Object.freeze({...common,...readDrawingExtension({
            entries:entries,model:packageModel,pkg: pkg,owner:partPath,art:identityNamespace,diagram:dgm,
            relationships:context.documentRelationshipNamespace,relAttr:context.relationshipAttributeNamespace,
        },extension,(id,mode)=>imageResource(entries,packageModel,
            drawingRelationships.find(item=>item.id===id),id,context,mode))});
        const blip = findOoxmlElements(anchor, drawingNamespace(anchor), 'blip')[0];
        const chart = findOoxmlElements(anchor, chartNamespace(anchor), 'chart')[0];
        if (blip&&top?.name.localName!=='sp') {
            const embed = getOoxmlAttribute(blip, context.relationshipAttributeNamespace, 'embed');
            const imageRelationshipId = embed || getOoxmlAttribute(blip, context.relationshipAttributeNamespace, 'link');
            const imageRelationship = drawingRelationships.find(({ id }) => id === imageRelationshipId);
            const crop = readWorksheetCrop(top);
            const camera = top?.name.localName === 'pic' ? readWorksheetCamera(top) : undefined;
            const attachmentPartPath = attachments.get(String(numericId));
            const resource = imageResource(entries, packageModel, imageRelationship, imageRelationshipId, context,embed?'Internal':'External');
            return Object.freeze({
                ...common, kind: attachmentPartPath ? 'attachment' : camera ? 'camera' : 'image', ...resource,
                ...(!camera&&!attachmentPartPath&&top?.name.localName==='pic' && {tree:readWorksheetShapeTree(top,textImage,theme)}),
                ...(top?.name.localName !== 'pic' && { indirectObject:true }),
                ...(attachmentPartPath ? { attachmentPartPath } : {}),
                ...(camera ? { camera } : {}),
                ...(crop ? { crop } : {}),
            });
        }
        if (chart) {
            const chartRelationshipId = getOoxmlAttribute(chart, context.relationshipAttributeNamespace, 'id');
            const chartRelationship = drawingRelationships.find(({ id }) => id === chartRelationshipId);
            if (!chartRelationship || chartRelationship.targetMode !== 'Internal'
                || chartRelationship.type !== context.documentRelationshipNamespace + '/chart'
                || ooxmlContentTypeForPart(packageModel.contentTypes, chartRelationship.resolvedTarget)?.toLowerCase()
                    !== 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
                throw new Error(`XLSX drawing chart relationship is invalid: ${chartRelationshipId}`);
            const part = chartRelationship.resolvedTarget;
            const userShapes = readChartShapes(entries, packageModel, context, part);
            const chartContent = parseWordChartContent(pkg, part);
            const resolved = chartContent && readXlsxChartStyles(entries, packageModel, part);
            const {diagnostics,...styles}=resolved??{};
            return Object.freeze({
                ...common, kind: 'chart', relationshipId: chartRelationship.id,
                chartPartPath: chartRelationship.resolvedTarget,
                ...(diagnostics?.length&&{resourceDiagnostic:{code:'XLSX_CHART_STYLE_REFERENCE',partPath:part,message:diagnostics.join(', ')}}),
                ...optionalField('chart', resolved || userShapes ? { ...chartContent, ...styles, ...(userShapes && {userShapes}) } : chartContent),
            });
        }
        const pivotDrawing = pivotDrawings.get(anchor);
        const slicer = pivotDrawing?.kind === 'slicer' ? pivotDrawing.element : undefined;
        const slicerName = getOoxmlAttribute(slicer, '', 'name');
        if (slicerName) {
            // External rewrites absolute slicers as editAs="absolute" with two
            // markers. The fallback transform retains the physical size even
            // if the grid's font metrics differ between applications.
            if(common.anchor.kind==='twoCell'&&getOoxmlAttribute(anchor,'','editAs')==='absolute'){
                const transform=findOoxmlElements(anchor,identityNamespace,'xfrm').find(n=>{
                    const extent=firstOoxmlElement(n,identityNamespace,'ext');
                    return Number(getOoxmlAttribute(extent,'','cx'))>0 && Number(getOoxmlAttribute(extent,'','cy'))>0;
                });
                if(transform){
                    const pos=firstOoxmlElement(transform,identityNamespace,'off');
                    const size=firstOoxmlElement(transform,identityNamespace,'ext');
                    const [x,y,width,height]=([[pos,'x'],[pos,'y'],[size,'cx'],[size,'cy']] as const)
                        .map(([node,key])=>Number(getOoxmlAttribute(node,'',key)));
                    if([x,y,width,height].every(v=>v!==undefined&&Number.isSafeInteger(v)&&v>=0))
                        common.anchor=Object.freeze({kind:'absolute',x:emuPixels(x),y:emuPixels(y),
                            width:emuPixels(width),height:emuPixels(height)});
                }
            }
            return Object.freeze({ ...common, kind: 'slicer', slicerName });
        }
        const shape = top?.name.localName === 'sp' || top?.name.localName === 'cxnSp' ? top
            : findOoxmlElements(anchor, anchor.name.namespaceUri, 'sp')[0];
        const timeline = pivotDrawing?.kind === 'timeline' ? pivotDrawing.element : undefined;
        const timelineName=getOoxmlAttribute(timeline,'','name');
        if(timelineName) return Object.freeze({...common,kind:'timeline',timelineName,
            ...(shape?{tree:readWorksheetShapeTree(shape,textImage,theme)}:{})});
        if (shape) {
            const textBox=booleanAttribute(findOoxmlElements(shape,shape.name.namespaceUri,'cNvSpPr')[0],'txBox',false);
            return Object.freeze({ ...common, kind: 'shape', ...(textBox && {textBox:true}), ...(shape!==top && {indirectObject:true}),
                tree: readWorksheetShapeTree(shape,textImage,theme) });
        }
        return Object.freeze({ ...common, kind: 'unknown' });
    });
    // Preserve the original slots of unrelated DrawingML objects. Equal
    // worksheet z-orders retain document order, including the default zero.
    if (controls.size>1) {
        const order=anchors.filter(item=>'control' in item)
            .sort((a,b)=>(a.control?.anchor?.zOrder??0)-(b.control?.anchor?.zOrder??0));
        let index=0;
        for (const [slot,item] of anchors.entries()) if ('control' in item && item.control) anchors[slot]=itemAt(order, index++);
    }
    return Object.freeze(anchors);
}

function parseAnchor(source: ReturnType<typeof readWorksheetAnchorSource>) {
    const marker = (point: NonNullable<typeof source.from>) => Object.freeze({ row: point.row + 1, column: point.column + 1,
        rowOffset: emuPixels(point.rowOffsetEmu), columnOffset: emuPixels(point.columnOffsetEmu) });
    if (source.to && source.from) return Object.freeze({ kind: 'twoCell', from: marker(source.from), to: marker(source.to) });
    const size = { width: emuPixels(source.widthEmu), height: emuPixels(source.heightEmu) };
    return source.from ? Object.freeze({ kind: 'oneCell', from: marker(source.from), ...size })
        : Object.freeze({ kind: 'absolute', x: emuPixels(source.xEmu), y: emuPixels(source.yEmu), ...size });
}
function relationshipById(model: OoxmlPackageModel, sourcePart: string, id: string) {
    return model.relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships.find((relationship) => relationship.id === id);
}
function drawingNamespace(element: OoxmlXmlElement) {
    return findOoxmlElements(element, OOXML_NAMESPACE.drawingml, 'blip').length ? OOXML_NAMESPACE.drawingml : OOXML_NAMESPACE.strictDrawingml;
}
function chartNamespace(element: OoxmlXmlElement) {
    return findOoxmlElements(element, OOXML_NAMESPACE.chart, 'chart').length ? OOXML_NAMESPACE.chart : 'http://purl.oclc.org/ooxml/drawingml/chart';
}
function requiredUnsigned(element: OoxmlXmlElement, name: string): number {
    const raw = getOoxmlAttribute(element, '', name)?.trim();
    if (!raw || !/^[+-]?\d+$/u.test(raw) || Number(raw) < 0 || Number(raw) > 4294967295)
        throw new Error('XLSX drawing ' + name + ' is invalid');
    return Number(raw);
}
function booleanAttribute(element: OoxmlXmlElement | undefined, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? fallback : raw === '1' || raw === 'true' || raw === 'on';
}
function emuPixels(value: number | undefined) { return Math.round((value ?? NaN) / EMU_PER_PIXEL * 1000) / 1000; }
function resourceIssue(code: string, message: string, relationshipId: string | undefined, partPath?: string) {
    return Object.freeze({ code, message, ...(relationshipId ? { relationshipId } : {}), ...(partPath ? { partPath } : {}) });
}

export function imageResource(entries: OoxmlArchiveEntries, model: OoxmlPackageModel, relationship: OoxmlPackageRelationship | undefined, relationshipId: string | undefined, context: DrawingContext, expectedMode?: string) {
    const external = relationship?.targetMode === 'External';
    const resourcePartPath = relationship?.targetMode === 'Internal' ? relationship.resolvedTarget : undefined;
    const mimeType = resourcePartPath ? ooxmlContentTypeForPart(model.contentTypes, resourcePartPath)?.toLowerCase() : undefined;
    const resourceDiagnostic = imageResourceIssue(entries, relationship, relationshipId,
        context.documentRelationshipNamespace + '/image', resourcePartPath, mimeType,expectedMode);
    return { ...optionalField('relationshipId', relationshipId), external,
        ...(resourcePartPath ? { resourcePartPath, ...optionalField('mimeType', mimeType) } : {}),
        ...(resourceDiagnostic ? { resourceDiagnostic } : external ? { target: relationship.target } : {}) };
}

function imageResourceIssue(entries: OoxmlArchiveEntries, relationship: OoxmlPackageRelationship | undefined, id: string | undefined, expectedType: string, path: string | undefined, mimeType: string | undefined,expectedMode: string | undefined) {
    if (!relationship) return resourceIssue('missing-relationship', 'The drawing image relationship is missing.', id);
    if (relationship.type !== expectedType || expectedMode && relationship.targetMode!==expectedMode) return resourceIssue('invalid-relationship', 'The drawing relationship does not target an image.', id, path);
    if (!path) return undefined;
    if (!entries.has(path)) return resourceIssue('missing-part', 'The drawing image part is missing.', id, path);
    const issue = xlsxImageIssue(entries.get(path),mimeType);
    if (issue) return resourceIssue(issue, issue==='unsupported-image-type'
        ? 'The drawing image format is not supported for preview.'
        : 'The picture does not match its declared content type.', id, path);
    return undefined;
}
