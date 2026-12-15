// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/spreadsheetDrawing.mjs
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { officePackageFromArchive } from '@mokrew/document/opc/opc/package';
import { getMimeTypeByPartPath } from '@mokrew/document/opc/projection/pathUtils';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseWordChartContent } from './chartContent.js';
import { slicerDrawingNamespace,timelineDrawingNamespace } from './pivotLinkedParts.js';
import { drawingObjectProperties, readWorksheetAnchorSource, readWorksheetCrop, readWorksheetDrawingRotation, readWorksheetShapeTree, worksheetDrawingObject } from './worksheetDrawingSource.js';
import { readXlsxChartStyles } from './chartSourceStyles.js';
import { readXlsxWorksheetControls } from './worksheetFormControls.js';
import { readWorksheetCamera } from './cameraDrawing.js';
import { readXlsxDrawingIdentity } from './objectIdentity.js';

const EMU_PER_PIXEL = 9_525;
const displayImageTypes = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/webp', 'image/svg+xml']);

export function parseXlsxWorksheetDrawings(entries, worksheetRoot, context) {
    const references = childOoxmlElements(worksheetRoot, context.spreadsheetNamespace, 'drawing');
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
    const document = inspectXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || !isSpreadsheetDrawing(root.name.namespaceUri) || root.name.localName !== 'wsDr')
        throw new Error(`XLSX spreadsheet drawing root is invalid: ${partPath}`);
    const drawingRelationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === partPath)?.relationships ?? [];
    const controls = readXlsxWorksheetControls(entries,worksheetRoot,context,packageModel);
    const objects = firstOoxmlElement(worksheetRoot,context.spreadsheetNamespace,'oleObjects');
    const attachments = new Map((objects ? childOoxmlElements(objects, context.spreadsheetNamespace, 'oleObject') : []).flatMap(object=>{
        if (getOoxmlAttribute(object,'','progId') !== 'Package' || getOoxmlAttribute(object,'','link')) return [];
        const id = getOoxmlAttribute(object,'','shapeId');
        const ref = getOoxmlAttribute(object,context.relationshipAttributeNamespace,'id');
        const relationship = packageModel.relationshipSets.find(set=>set.sourcePart===context.worksheetPart)?.relationships.find(item=>item.id===ref);
        if(!id || relationship?.type!==context.documentRelationshipNamespace+'/oleObject'
            || relationship.targetMode!=='Internal' || !entries.has(relationship.resolvedTarget)) return [];
        return [[id,relationship.resolvedTarget]];
    }));
    const pkg = { ...officePackageFromArchive(entries), readXmlPart: path => inspectXlsxPartTree(entries, path) };
    const ids = new Set();
    const identities = new Set();
    const identityNamespace = root.name.namespaceUri === OOXML_NAMESPACE.spreadsheetDrawing
        ? OOXML_NAMESPACE.drawingml : OOXML_NAMESPACE.strictDrawingml;
    let thumbnailBytes=0;
    const textImage=id=>{
        const rel=drawingRelationships.find(item=>item.id===id&&item.targetMode==='Internal'&&item.type===context.documentRelationshipNamespace+'/image');
        const bytes=rel&&entries.get(rel.resolvedTarget);
        const mime=rel&&getMimeTypeByPartPath(rel.resolvedTarget);
        if(!bytes||!['image/png','image/jpeg','image/gif','image/webp'].includes(mime)||thumbnailBytes+bytes.length>4_194_304)return;
        thumbnailBytes+=bytes.length;
        return 'data:'+mime+';base64,'+Buffer.from(bytes).toString('base64');
    };
    const anchors = childOoxmlElements(root).map((anchor, index) => {
        if (!isSpreadsheetDrawing(anchor.name.namespaceUri)
            || !['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'].includes(anchor.name.localName))
            throw new Error(`Unsupported XLSX spreadsheet drawing anchor: ${anchor.name.qualifiedName}`);
        const top = worksheetDrawingObject(anchor);
        const properties = (top && drawingObjectProperties(top)) ?? findOoxmlElements(anchor, anchor.name.namespaceUri, 'cNvPr')[0];
        if (!properties)
            throw new Error(`XLSX spreadsheet drawing non-visual properties are missing: ${index}`);
        const numericId = requiredUnsigned(properties, 'id');
        if (ids.has(numericId))
            throw new Error(`Duplicate XLSX drawing id: ${numericId}`);
        ids.add(numericId);
        const identity = readXlsxDrawingIdentity(properties, identityNamespace);
        const id = `${context.stableSheetId}:drawing:${identity ?? `${partPath}:${numericId}`}`;
        if (identities.has(id)) throw new Error(`Duplicate XLSX drawing identity: ${id}`);
        identities.add(id);
        const name = getOoxmlAttribute(properties, undefined, 'name') ?? `Drawing ${numericId}`;
        const rotation = readWorksheetDrawingRotation(top);
        const common = {
            id,
            numericId,
            name,
            ...(rotation===undefined ? {} : {rotation}),
            ...(getOoxmlAttribute(properties, undefined, 'descr') ? { alt: getOoxmlAttribute(properties, undefined, 'descr') } : {}),
            ...(getOoxmlAttribute(properties, '', 'title') ? { title: getOoxmlAttribute(properties, '', 'title') } : {}),
            hidden: booleanAttribute(properties, 'hidden', false),
            anchor: parseAnchor(anchor),
            anchorSource: readWorksheetAnchorSource(anchor),
            drawingPartPath: partPath,
        };
        if (top?.name.localName === 'grpSp')
            return Object.freeze({ ...common, kind: 'group', tree: readWorksheetShapeTree(top,textImage) });
        const control=controls.get(String(numericId));
        if (control) return Object.freeze({ ...common, kind:'control', control, ...(top ? {tree:readWorksheetShapeTree(top,textImage)} : {}) });
        const blip = findOoxmlElements(anchor, drawingNamespace(anchor), 'blip')[0];
        const chart = findOoxmlElements(anchor, chartNamespace(anchor), 'chart')[0];
        if (blip&&top?.name.localName!=='sp') {
            const imageRelationshipId = getOoxmlAttribute(blip, context.relationshipAttributeNamespace, 'embed')
                ?? getOoxmlAttribute(blip, context.relationshipAttributeNamespace, 'link');
            const imageRelationship = drawingRelationships.find(({ id }) => id === imageRelationshipId);
            const crop = readWorksheetCrop(top);
            const camera = top?.name.localName === 'pic' ? readWorksheetCamera(top) : undefined;
            const attachmentPartPath = attachments.get(String(numericId));
            const resourcePartPath = imageRelationship?.targetMode === 'Internal' ? imageRelationship.resolvedTarget : undefined;
            const mimeType = resourcePartPath ? getMimeTypeByPartPath(resourcePartPath) : undefined;
            const resourceDiagnostic = imageResourceIssue(entries, imageRelationship, imageRelationshipId,
                context.documentRelationshipNamespace + '/image', resourcePartPath, mimeType);
            return Object.freeze({
                ...common, kind: attachmentPartPath ? 'attachment' : camera ? 'camera' : 'image', relationshipId: imageRelationshipId,
                ...(top?.name.localName !== 'pic' && { indirectObject:true }),
                ...(attachmentPartPath ? { attachmentPartPath } : {}),
                ...(camera ? { camera } : {}),
                ...(crop ? { crop } : {}),
                external: imageRelationship?.targetMode === 'External',
                ...(resourcePartPath ? { resourcePartPath, mimeType } : {}),
                ...(resourceDiagnostic ? { resourceDiagnostic } : imageRelationship?.targetMode === 'External' ? { target: imageRelationship.target } : {}),
            });
        }
        if (chart) {
            const chartRelationshipId = getOoxmlAttribute(chart, context.relationshipAttributeNamespace, 'id');
            const chartRelationship = drawingRelationships.find(({ id }) => id === chartRelationshipId);
            if (!chartRelationship || chartRelationship.targetMode !== 'Internal')
                throw new Error(`XLSX drawing chart relationship is invalid: ${chartRelationshipId}`);
            const part = chartRelationship.resolvedTarget;
            const chartContent = parseWordChartContent(pkg, part);
            const styles = chartContent && readXlsxChartStyles(entries, packageModel, part);
            return Object.freeze({
                ...common, kind: 'chart', relationshipId: chartRelationshipId,
                chartPartPath: chartRelationship.resolvedTarget,
                chart: styles ? { ...chartContent, ...styles } : chartContent,
            });
        }
        const slicer = findOoxmlElements(anchor, slicerDrawingNamespace, 'slicer')[0];
        const slicerName = getOoxmlAttribute(slicer, '', 'name');
        if (slicerName) {
            // WPS rewrites absolute slicers as editAs="absolute" with two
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
                    const [x,y,width,height]=[[pos,'x'],[pos,'y'],[size,'cx'],[size,'cy']]
                        .map(([node,key])=>Number(getOoxmlAttribute(node,'',key)));
                    if([x,y,width,height].every(v=>Number.isSafeInteger(v)&&v>=0))
                        common.anchor=Object.freeze({kind:'absolute',x:emuPixels(x),y:emuPixels(y),
                            width:emuPixels(width),height:emuPixels(height)});
                }
            }
            return Object.freeze({ ...common, kind: 'slicer', slicerName });
        }
        const shape = top?.name.localName === 'sp' || top?.name.localName === 'cxnSp' ? top
            : findOoxmlElements(anchor, anchor.name.namespaceUri, 'sp')[0];
        const timeline = findOoxmlElements(anchor,timelineDrawingNamespace,'timeslicer')[0];
        const timelineName=getOoxmlAttribute(timeline,'','name');
        if(timelineName) return Object.freeze({...common,kind:'timeline',timelineName,
            ...(shape?{tree:readWorksheetShapeTree(shape,textImage)}:{})});
        if (shape) {
            const textBox=booleanAttribute(findOoxmlElements(shape,shape.name.namespaceUri,'cNvSpPr')[0],'txBox',false);
            return Object.freeze({ ...common, kind: 'shape', ...(textBox && {textBox:true}), ...(shape!==top && {indirectObject:true}),
                tree: readWorksheetShapeTree(shape,textImage) });
        }
        return Object.freeze({ ...common, kind: 'unknown' });
    });
    return Object.freeze(anchors);
}

function parseAnchor(anchor) {
    if (anchor.name.localName === 'twoCellAnchor')
        return Object.freeze({ kind: 'twoCell', from: parseMarker(firstOoxmlElement(anchor, anchor.name.namespaceUri, 'from')), to: parseMarker(firstOoxmlElement(anchor, anchor.name.namespaceUri, 'to')) });
    if (anchor.name.localName === 'oneCellAnchor') {
        const extent = firstOoxmlElement(anchor, anchor.name.namespaceUri, 'ext');
        return Object.freeze({ kind: 'oneCell', from: parseMarker(firstOoxmlElement(anchor, anchor.name.namespaceUri, 'from')),
            width: emuPixels(requiredNumber(extent, 'cx')), height: emuPixels(requiredNumber(extent, 'cy')) });
    }
    const position = firstOoxmlElement(anchor, anchor.name.namespaceUri, 'pos');
    const extent = firstOoxmlElement(anchor, anchor.name.namespaceUri, 'ext');
    return Object.freeze({ kind: 'absolute', x: emuPixels(requiredNumber(position, 'x')), y: emuPixels(requiredNumber(position, 'y')),
        width: emuPixels(requiredNumber(extent, 'cx')), height: emuPixels(requiredNumber(extent, 'cy')) });
}
function parseMarker(element) {
    if (!element) throw new Error('XLSX drawing marker is missing');
    const value = (name) => Number(elementText(firstOoxmlElement(element, element.name.namespaceUri, name)));
    const row = value('row');
    const column = value('col');
    const rowOffset = value('rowOff');
    const columnOffset = value('colOff');
    if (![row, column, rowOffset, columnOffset].every(Number.isFinite) || row < 0 || column < 0)
        throw new Error('XLSX drawing marker is invalid');
    return Object.freeze({ row: row + 1, column: column + 1, rowOffset: emuPixels(rowOffset), columnOffset: emuPixels(columnOffset) });
}
function relationshipById(model, sourcePart, id) {
    return model.relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships.find((relationship) => relationship.id === id);
}
function drawingNamespace(element) {
    return findOoxmlElements(element, OOXML_NAMESPACE.drawingml, 'blip').length ? OOXML_NAMESPACE.drawingml : OOXML_NAMESPACE.strictDrawingml;
}
function chartNamespace(element) {
    return findOoxmlElements(element, OOXML_NAMESPACE.chart, 'chart').length ? OOXML_NAMESPACE.chart : 'http://purl.oclc.org/ooxml/drawingml/chart';
}
function isSpreadsheetDrawing(value) {
    return value === OOXML_NAMESPACE.spreadsheetDrawing || value === 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';
}
function requiredUnsigned(element, name) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (!raw || !/^\d+$/u.test(raw)) throw new Error(`XLSX drawing ${name} is invalid`);
    return Number(raw);
}
function requiredNumber(element, name) {
    const value = Number(getOoxmlAttribute(element, undefined, name));
    if (!Number.isFinite(value)) throw new Error(`XLSX drawing ${name} is invalid`);
    return value;
}
function booleanAttribute(element, name, fallback) {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? fallback : raw === '1' || raw === 'true' || raw === 'on';
}
function elementText(element) {
    return element?.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('') ?? '';
}
function emuPixels(value) { return Math.round(value / EMU_PER_PIXEL * 1000) / 1000; }
function resourceIssue(code, message, relationshipId, partPath) {
    return Object.freeze({ code, message, ...(relationshipId ? { relationshipId } : {}), ...(partPath ? { partPath } : {}) });
}

function imageResourceIssue(entries, relationship, id, expectedType, path, mimeType) {
    if (!relationship) return resourceIssue('missing-relationship', 'The drawing image relationship is missing.', id);
    if (relationship.type !== expectedType) return resourceIssue('invalid-relationship', 'The drawing relationship does not target an image.', id, path);
    if (!path) return undefined;
    if (!entries.has(path)) return resourceIssue('missing-part', 'The drawing image part is missing.', id, path);
    if (!displayImageTypes.has(mimeType)) return resourceIssue('unsupported-image-type', 'The drawing image format is not supported for preview.', id, path);
    return undefined;
}
