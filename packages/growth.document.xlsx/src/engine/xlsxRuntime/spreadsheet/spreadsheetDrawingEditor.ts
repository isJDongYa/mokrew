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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { optionalField, omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type { XlsxWorksheetDrawing, XlsxWorksheetModel } from './spreadsheetTypes.js';
import type {
  OoxmlArchiveEntries, OoxmlRelationshipMutation, OoxmlXmlAttribute,
  OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode,
} from '@mokrew/document/opc/ooxml/index';
import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { convertStrictDrawingPercentages } from './conformanceLexicals.js';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { embeddedShapes,worksheetPackageAttachment } from '../ast/removableObjects.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, cloneOoxmlNode, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { appendFilteredSeries,chart2012,clearNativeSeriesFilter,importNativeChartFilter,resolveChartExclusions,setFullReference } from './chartFilter.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { appendXlsxStandaloneChartSheet, cloneXlsxPartGraph } from './workbookEditor.js';
import { chartSourceRange } from './chartSourceRange.js';
import { rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { parseXlsxWorksheetDrawings } from './spreadsheetDrawing.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { parseXlsxSharedStringTable } from './sharedStrings.js';
import { sheetDrawingBox, sheetAddress, sheetAxes, sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { editChartPresentation } from './chartPresentationEditor.js';
import { readChartStyleChoice } from './chartSourceStyles.js';
import { editChartLayout } from './chartManualLayout.js';
import { drawingObjectProperties, worksheetDrawingObject } from './worksheetDrawingSource.js';
import { linkWorksheetImage, storeWorksheetImage } from './worksheetImageMedia.js';
import { worksheetWordArt } from '@mokrew/xlsx-shared/worksheet-shapes';
import { createWorksheetShape, createShapeGeometry } from './worksheetShapeEditor.js';
import { xlsxMarkerValues } from './objectAnchor.js';
import { controlChoice, controlRemovalOwner } from '../compatibility/controlHosts.js';
import { hasXlsxControlCaption, insertXlsxCheckbox, moveXlsxBoundObject } from './worksheetFormControls.js';
import { slicerDrawingNamespace } from './pivotLinkedParts.js';
import { createOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { cameraExtensionUri,cameraSourceRange } from './cameraDrawing.js';
import { cameraPair,moveCameraPair,removeCameraPair } from './cameraLegacy.js';
import { identifyXlsxDrawing } from './objectIdentity.js';

const DRAWING_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
import type { DrawingAnchor } from './worksheetFormControls.js';
import {isList} from './array.js';
type DrawingPoint = Parameters<typeof xlsxMarkerValues>[0];
type Context = ReturnType<typeof drawingContext>;
type Owner = Pick<Context,'sheet'|'inspection'>;
type Drawing = ReturnType<typeof openDrawing>;
type DrawingKey = {sheetId:string;drawingId:string};
type InsertTarget = {sheetId:string;anchor:DrawingAnchor};
type ImageSource = Parameters<typeof storeWorksheetImage>[2];
type Chart = ReturnType<typeof chartEditingContext>;
type ChartParts = Pick<Chart,'context'|'root'|'area'|'ns'|'prefix'>;
type ChartReader = (formula:string, full?:boolean, vector?:boolean) => ChartValues|undefined;
type ChartCache = {root:OoxmlXmlElement;ns:string;prefix:string;part:string;document:OoxmlXmlDocument};
type Effect = {kind:string;color?:string;amount?:number};
type Paint = {kind:'gradient';color:string;end:string;angle?:number} |
    {kind:'pattern';color:string;end:string;pattern:string} | ({kind:'image';tile?:boolean} & ImageSource);
type ImageLink = {key:ReturnType<typeof ooxmlName>;id:string};
type TextStyle = {
    range?:{start:number;end:number}; font?:string; size?:number; valign?:string; align?:string; indent?:number; preset?:string;
    rotation3d?:string; outline?:{width?:number;color:string;dash?:string}|null;
    color?:string; paint?:Paint; effect?:Effect; bold?:boolean; italic?:boolean; underline?:boolean; strike?:boolean; clear?:boolean;
};
type PictureStyle = {mode?:string;brightness?:number;transparent?:string|null};
type DrawingStyle = {
    hidden?:boolean; order?:string; flipH?:boolean; flipV?:boolean; fromShape?:string; geometry?:string;
    points?:readonly {x:number;y:number}[]; opacity?:number; fill?:string; stroke?:string; strokeTheme?:string;
    resetBorder?:boolean; lineWidth?:number; lineOpacity?:number; dash?:string; rotation3d?:string;
    pictureShape?:string; picture?:PictureStyle; text?:TextStyle; effect?:Effect;
};
type ChartValues = readonly (string|number|undefined)[];
type ChartSpec = {valuesFormula:string;name?:string;nameFormula?:string};
type ChartData = {categories?:ChartValues;values?:ChartValues};
type PivotChart = {source:string;format:number;data:ChartData};
type ChartSeries = ChartSpec & {index:number;names?:ChartValues;data:ChartData};
type ChartOptions = {grouping?:string;markers?:boolean;pieVariant?:string;scatterStyle?:string};
type AddChart = InsertTarget & ChartOptions & {
    name:string; chartType:string; title?:string; categoriesFormula?:string; valuesFormula:string;
    seriesName?:string; seriesNameFormula?:string; extraSeries?:readonly ChartSpec[];
    categoryAxis?:string; manualLayout?:Parameters<typeof editChartLayout>[1]; legend?:boolean; showPercentLabels?:boolean;
};
type ChartSelection = {kind?:string;series:readonly number[];categories:readonly number[];seriesOrder?:readonly number[]};
type ChartSource = {source:string;includesHeader?:boolean;rows:boolean};
type ChartElements = {
    horizontal?:boolean; vertical?:boolean; horizontalTitle?:string; verticalTitle?:string;
    horizontalGrid?:boolean; verticalGrid?:boolean; horizontalMinorGrid?:boolean; verticalMinorGrid?:boolean;
    secondaryHorizontal?:boolean; secondaryVertical?:boolean; secondaryHorizontalTitle?:string; secondaryVerticalTitle?:string;
    dropLines?:boolean;hiLowLines?:boolean;upDownBars?:boolean;
    manualLayout?:Parameters<typeof editChartLayout>[1]; axisId?:string; axisLine?:string|null; barGap?:number;
    builtInStyle?:number; dataTable?:boolean; dataTableKeys?:boolean; grid?:boolean;
    remove?:string; seriesIndex?:number; smooth?:boolean; titleOverlay?:boolean;
};
type ChartAppearance = {element?:string;color?:string;pointIndex?:number;seriesIndex?:number;reset?:boolean;
    shadow?:boolean;line?:boolean;text?:TextStyle};
type ChartChange = DrawingKey & (
    | ({kind:'sheet.setChartElements'} & ChartElements)
    | {kind:'sheet.setChartTitle';title:string}
    | ({kind:'sheet.setChartSelection'} & ChartSelection)
    | ({kind:'sheet.setChartAppearance'} & ChartAppearance)
    | ({kind:'sheet.setChartSource'} & ChartSource)
    | ({kind:'sheet.setChartDataLabels'|'sheet.setChartErrorBars'|'sheet.setChartSecondaryAxis'|'sheet.setChartAxisScale'|'sheet.setChartLegend'|'sheet.setChartDisplay'} & Parameters<typeof editChartPresentation>[1])
);
const EMU_PER_PIXEL = 9_525;
const strictSpreadsheetDrawing = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';
const CHART_TYPES = new Map([['bar', 'barChart'], ['horizontalBar', 'barChart'], ['line', 'lineChart'],
    ['pie', 'pieChart'], ['scatter', 'scatterChart'], ['area', 'areaChart'], ['radar', 'radarChart'],
    ['stock', 'stockChart'], ['combo', 'barChart']]);

export function applyXlsxAddImageEdit(entries: Map<string, Uint8Array>, edit: InsertTarget & ImageSource & {name:string;alt?:string}) {
    validateText(edit.name, 'image name');
    validateText(edit.alt ?? '', 'image alternative text');
    const before = snapshotXlsxPartState(entries);
    const context = drawingContext(entries, edit.sheetId);
    const drawing = ensureDrawing(entries, context);
    const mediaPart = storeWorksheetImage(entries, context.inspection.parts.workbook, edit);
    const relationshipId = linkWorksheetImage(entries, drawing.partPath, mediaPart, context.inspection.profile);
    appendDrawing(entries, drawing, edit.anchor, createPicture(drawing, nextDrawingId(drawing.root), edit, relationshipId));
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

export function applyXlsxAddCameraEdit(entries: Map<string, Uint8Array>, edit: InsertTarget & {name:string;source:string;dataBase64:string}) {
    validateText(edit.name, 'camera name');
    validateAnchor(edit.anchor);
    const context = drawingContext(entries,edit.sheetId);
    const capture = cameraSourceRange(context.workbook.sheets,context.sheet,edit.source);
    const drawing = ensureDrawing(entries,context);
    const media = storeWorksheetImage(entries,context.inspection.parts.workbook,{mimeType:'image/png',dataBase64:edit.dataBase64});
    const relationshipId = linkWorksheetImage(entries,drawing.partPath,media,context.inspection.profile);
    const xdr=drawing.root.name.namespaceUri;
    const a=xdr===strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const prefix=ensureNamespace(drawing.root,'a',a);
    const a14=ensureNamespace(drawing.root,'a14',OOXML_NAMESPACE.drawing2010);
    const picture=createPicture(drawing,nextDrawingId(drawing.root),edit,relationshipId);
    const properties=requiredDrawingChild(requiredDrawingChild(picture,xdr,'nvPicPr'),xdr,'cNvPicPr');
    const camera=ooxmlElement(ooxmlName(a14,'cameraTool',OOXML_NAMESPACE.drawing2010),[
        unqualified('cellRange',capture.source),unqualified('spid','0'),
    ]);
    properties.children.push(ooxmlElement(ooxmlName(prefix,'extLst',a),[],[
        ooxmlElement(ooxmlName(prefix,'ext',a),[unqualified('uri',cameraExtensionUri)],[camera]),
    ]));
    appendDrawing(entries,drawing,edit.anchor,picture);
    parseXlsxWorksheetModel(entries,edit.sheetId);
}

export function applyXlsxAddAttachmentEdit(entries: Map<string, Uint8Array>, edit: {sheetId:string;cell:string;fileName:string;dataBase64:string;previewBase64:string}) {
    const context=drawingContext(entries,edit.sheetId);
    const {spreadsheetml:ns,relationshipAttributes:r,documentRelationships:owner}=context.inspection.profile;
    if(ns!==OOXML_NAMESPACE.spreadsheetml) throw new Error('Native embedded packages require Transitional OOXML');
    const from=typeof edit.cell==='string' && sheetAddress(edit.cell);
    if(!from || from.row>=1_048_576 || from.column>16_381) throw new Error('Choose a cell with room for the attachment');
    const name=edit.fileName;
    validateText(name,'attachment filename');
    if(!name.trim() || !name.isWellFormed() || /[\\/\uFFFE\uFFFF]/u.test(name) || name==='.' || name==='..') {
        throw new TypeError('Enter a valid attachment filename');
    }
    const limit=20*1024*1024;
    if(typeof edit.dataBase64!=='string' || edit.dataBase64.length>Math.ceil(limit/3)*4) throw new RangeError('XLSX attachments are limited to 20 MiB');
    const bytes=Buffer.from(edit.dataBase64,'base64');
    if(bytes.length>limit || bytes.toString('base64')!==edit.dataBase64) throw new TypeError('Attachment bytes are invalid');

    const drawing=ensureDrawing(entries,context);
    const sheetPart=context.sheet.partPath;
    const worksheet=readXlsxPartTree(entries, sheetPart);
    const root=requiredWorksheetRoot(worksheet,context);
    let attachments=firstOoxmlElement(root,ns,'oleObjects');
    if(!attachments) {
        attachments=ooxmlElement(ooxmlName(root.name.prefix,'oleObjects',ns));
        insertWorksheetChild(root,ns,attachments);
    }
    const source=context.inspection.parts.workbook;
    const directory=path.posix.join(path.posix.dirname(source),'embeddings');
    const part=uniquePart(entries,directory,'oleObject','.bin');
    entries.set(part,createOfficeFileAttachment(name,bytes));
    updateOoxmlContentTypes(entries,{overrides:{[part]:'application/vnd.openxmlformats-officedocument.oleObject'}}, xlsxPartDrafts(entries));
    const image=storeWorksheetImage(entries,source,{mimeType:'image/png',dataBase64:edit.previewBase64});
    const shapeImage=linkWorksheetImage(entries,drawing.partPath,image,context.inspection.profile);
    const relationship=allocateRelationshipId(relationshipsFor(entries,sheetPart),'rIdAttachment');
    updateOoxmlRelationships(entries,sheetPart,{upsert:[{id:relationship,type:owner+'/oleObject',target:relative(sheetPart,part),targetMode:'Internal'}]}, xlsxPartDrafts(entries));
    const xdr=drawing.root.name.namespaceUri, prefix=ensureNamespace(root,'xdr',xdr), rPrefix=ensureNamespace(root,'r',r);
    // Existing package or control declarations may not have DrawingML shapes.
    const reserved=embeddedShapes(worksheet);
    let id=nextDrawingId(drawing.root);
    while (Number(id)<=0xffffffff && reserved.has(Number(id))) id=String(Number(id)+1);
    if (Number(id)>0xffffffff) throw new Error('No available worksheet attachment shapeId');
    const to={row:from.row+1,column:from.column+3};
    const picture=createPicture(drawing,id,{name,alt:name},shapeImage);
    appendDrawing(entries,drawing,{kind:'twoCell',from,to},picture);
    const objectAnchor=ooxmlElement(ooxmlName(root.name.prefix,'anchor',ns),[unqualified('moveWithCells',1)],
        [marker(prefix,xdr,'from',from),marker(prefix,xdr,'to',to)]);
    // The optional objectPr id denotes persistence. Keep the thumbnail in DrawingML.
    const settings=ooxmlElement(ooxmlName(root.name.prefix,'objectPr',ns),[
        unqualified('altText',name),unqualified('defaultSize',0),unqualified('autoPict',0),
    ],[objectAnchor]);
    attachments.children.push(ooxmlElement(ooxmlName(root.name.prefix,'oleObject',ns),[
        unqualified('progId','Package'),unqualified('dvAspect','DVASPECT_ICON'),unqualified('autoLoad',0),
        unqualified('shapeId',id),{name:ooxmlName(rPrefix,'id',r),value:relationship},
    ],[settings]));
    writeXlsxPartTree(entries, sheetPart, worksheet);
    parseXlsxWorksheetModel(entries,edit.sheetId);
}

export function applyXlsxAddCheckboxEdit(entries: Map<string,Uint8Array>, edit: import('./worksheetFormControls.js').AddControl) {
    insertXlsxCheckbox(entries,edit,(archive,context,command,anchor,shapeId)=>{
        const drawing=ensureDrawing(archive,{inspection:context.pack,sheet:context.sheet});
        const id=String(shapeId);
        const xdr=drawing.root.name.namespaceUri;
        const a=OOXML_NAMESPACE.drawingml;
        const ap=ensureNamespace(drawing.root,'a',a);
        const ap14=ensureNamespace(drawing.root,'a14',OOXML_NAMESPACE.drawing2010);
        const caption=command.controlType==='group'?'legend':
            !command.controlType || ['checkbox','radio'].includes(command.controlType)?'label':undefined;
        const shape=createWorksheetShape({kind:'sheet.addShape',name:command.name,text:hasXlsxControlCaption(command.controlType)?command.name:'',fill:'FFFFFF',stroke:'FFFFFF'},
            id,{prefix:drawing.root.name.prefix,namespace:xdr},{prefix:ap,namespace:a},caption);
        const props=drawingObjectProperties(shape);
        if (!props) throw new Error('XLSX control shape requires non-visual properties');
        const compat=ooxmlElement(ooxmlName(ap14,'compatExt',OOXML_NAMESPACE.drawing2010),[unqualified('spid','_x0000_s'+id)]);
        const extension=ooxmlElement(ooxmlName(ap,'ext',a),[unqualified('uri','{63B3BB69-23CF-44E3-9099-C40C66FF867C}')],[compat]);
        props.children.push(ooxmlElement(ooxmlName(ap,'extLst',a),[],[extension]));
        appendDrawing(archive,drawing,anchor,shape);
        return id;
    });
}

export function addNativeSlicerDrawing(entries: Map<string, Uint8Array>,edit: InsertTarget & {caption?:string;name:string;table?:boolean}) {
    const context=drawingContext(entries,edit.sheetId);
    const drawing=ensureDrawing(entries,context);
    const xdr=drawing.root.name.namespaceUri;
    const a=OOXML_NAMESPACE.drawingml;
    const ap=ensureNamespace(drawing.root,'a',a);
    const mc=OOXML_NAMESPACE.markupCompatibility;
    const compatibility=ensureNamespace(drawing.root,'mc',mc);
    const control=ensureNamespace(drawing.root,'slc',slicerDrawingNamespace);
    const fallback=createWorksheetShape({kind:'sheet.addShape',name:edit.name,text:edit.caption,fill:'DCEBF0',stroke:'3F697C'},
        nextDrawingId(drawing.root),{prefix:drawing.root.name.prefix,namespace:xdr},{prefix:ap,namespace:a});
    const element=ooxmlElement(ooxmlName(control,'slicer',slicerDrawingNamespace),[unqualified('name',edit.name)]);
    // A slicer is an XDR graphic frame. A bare slc:slicer in mc:Choice is skipped by native readers.
    const frameNode=(local: string)=>ooxmlName(drawing.root.name.prefix,local,xdr);
    const graphic=ooxmlElement(ooxmlName(ap,'graphic',a),[],[
        ooxmlElement(ooxmlName(ap,'graphicData',a),[unqualified('uri',slicerDrawingNamespace)],[element]),
    ]);
    const frame=ooxmlElement(frameNode('graphicFrame'),[unqualified('macro','')],[
        ooxmlElement(frameNode('nvGraphicFramePr'),[],[
            ooxmlElement(frameNode('cNvPr'),[unqualified('id',nextDrawingId(drawing.root)),unqualified('name',edit.name)]),
            ooxmlElement(frameNode('cNvGraphicFramePr')),
        ]),
        ooxmlElement(frameNode('xfrm'),[],[
            ooxmlElement(ooxmlName(ap,'off',a),[unqualified('x',0),unqualified('y',0)]),
            ooxmlElement(ooxmlName(ap,'ext',a),[unqualified('cx',0),unqualified('cy',0)]),
        ]),
        graphic,
    ]);
    const required=edit.table?ensureNamespace(drawing.root,'sle15','http://schemas.microsoft.com/office/drawing/2012/slicer'):
        ensureNamespace(drawing.root,'a14','http://schemas.microsoft.com/office/drawing/2010/main');
    const choice=ooxmlElement(ooxmlName(compatibility,'Choice',mc),[unqualified('Requires',required)],[frame]);
    const alternate=ooxmlElement(ooxmlName(compatibility,'AlternateContent',mc),[],[choice,
        ooxmlElement(ooxmlName(compatibility,'Fallback',mc),[],[fallback])]);
    appendDrawing(entries,drawing,edit.anchor,alternate);
}

export function applyXlsxInsertDrawingShapeEdit(entries: Map<string, Uint8Array>, edit: InsertTarget & Parameters<typeof createWorksheetShape>[0]) {
    const context = drawingContext(entries, edit.sheetId);
    const drawing = ensureDrawing(entries, context);
    const xdr = drawing.root.name.namespaceUri;
    const a = xdr === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const shape = createWorksheetShape(edit,nextDrawingId(drawing.root),{ prefix:drawing.root.name.prefix, namespace:xdr },
        { prefix:ensureNamespace(drawing.root,'a',a),namespace:a });
    appendDrawing(entries,drawing,edit.anchor,shape);
    parseXlsxWorksheetModel(entries,edit.sheetId);
}

function releaseDrawingResource(entries: Map<string, Uint8Array>,drawing: Pick<Drawing,'partPath'|'root'>,relationshipId: string | undefined) {

    // Several pictures (including grouped shapes) may embed the same r:id.
    let shared = false;
    if (relationshipId) visitOoxmlElements(drawing.root, element => {
        if (element.attributes.some(a => a.value === relationshipId &&
            ([OOXML_NAMESPACE.relationshipAttributes,OOXML_NAMESPACE.strictRelationshipAttributes]).some(uri=>uri===a.name.namespaceUri))) shared = true;
    });
    if (relationshipId && !shared) {
        const relationship = relationshipsFor(entries, drawing.partPath).find(({ id }) => id === relationshipId);
        updateOoxmlRelationships(entries, drawing.partPath, { removeIds: [relationshipId] }, xlsxPartDrafts(entries));
        if (relationship?.targetMode === 'Internal'
            && !readXlsxPackageGraph(entries).relationshipSets.some(set =>
                set.relationships.some(r => r.targetMode === 'Internal' && r.resolvedTarget === relationship.resolvedTarget))) {
            entries.delete(relationship.resolvedTarget);
            updateOoxmlContentTypes(entries, { overrides: { [relationship.resolvedTarget]: null }, cleanupOrphans: true }, xlsxPartDrafts(entries));
        }
    }
}

export function applyXlsxReplaceDrawingImageEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & ImageSource) {
    const { context, target, drawing, object } = objectEditingContext(entries, edit);
    const xdr = drawing.root.name.namespaceUri;
    const fill = object.name.localName === 'pic' && firstOoxmlElement(object, xdr, 'blipFill');
    const blip = fill && childOoxmlElements(fill).find(item => item.name.localName === 'blip'
        && ([OOXML_NAMESPACE.drawingml,OOXML_NAMESPACE.strictDrawingml]).some(uri=>uri===item.name.namespaceUri));
    if (target.kind !== 'image' || !blip) throw new Error('XLSX replacement requires a selected floating picture');
    const media = storeWorksheetImage(entries, context.inspection.parts.workbook, edit);
    const relationship = linkWorksheetImage(entries, drawing.partPath, media, context.inspection.profile);
    const ns = context.inspection.profile.relationshipAttributes;
    const prefix = ensureNamespace(drawing.root, 'r', ns);
    setOoxmlAttribute(blip, ooxmlName(prefix, 'embed', ns), relationship);
    setOoxmlAttribute(blip, ooxmlName(prefix, 'link', ns), undefined);
    releaseDrawingResource(entries,drawing,target.relationshipId);
    writeXlsxPartTree(entries, drawing.partPath, drawing.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
}

export function applyXlsxSetDrawingCropEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & {crop:Record<'left'|'right'|'top'|'bottom',number>;anchor?:DrawingAnchor}) {
    const { target, drawing, object } = objectEditingContext(entries, edit);
    const xdr = drawing.root.name.namespaceUri;
    const a = xdr === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const fill = target.kind === 'image' && object.name.localName === 'pic' && firstOoxmlElement(object,xdr,'blipFill');
    if (!fill) throw new Error('XLSX crop requires a selected floating picture');
    const locks = findOoxmlElements(object,a,'picLocks')[0];
    if (locks && ['1','true'].includes(getOoxmlAttribute(locks,'','noCrop')??'')) throw new Error('XLSX picture crop is locked');
    const keys = { l:'left', t:'top', r:'right', b:'bottom' } as const;
    const crop = edit.crop;
    if (!crop || Object.values(keys).some(side => !Number.isFinite(crop[side]) || crop[side] < -1 || crop[side] >= 1)) {
        throw new RangeError('XLSX crop fractions are outside the picture');
    }
    const values = {l:Math.round(crop.left*100_000),r:Math.round(crop.right*100_000),t:Math.round(crop.top*100_000),b:Math.round(crop.bottom*100_000)};
    if (values.l + values.r >= 100_000 || values.t + values.b >= 100_000) throw new RangeError('XLSX crop must leave visible content');
    const existing = firstOoxmlElement(fill,a,'srcRect');
    if (Object.values(values).every(value => value === 0)) {
        if (existing) fill.children.splice(fill.children.indexOf(existing),1);
    } else {
        const rectangle = existing ?? ooxmlElement(ooxmlName(ensureNamespace(drawing.root,'a',a),'srcRect',a));
        // Strict ST_Percentage requires the percent sign. Keep the same
        // 1/1000-percent quantization used for Transitional integers.
        for (const [side,value] of Object.entries(values)) {
            const lexical = xdr === strictSpreadsheetDrawing ? String(value / 1000) + '%' : String(value);
            setOoxmlAttribute(rectangle, ooxmlName('',side,''), value ? lexical : undefined);
        }
        if (!existing) {
            const fillMode = fill.children.findIndex(node => node.kind === 'element' && node.name.namespaceUri === a
                && ['stretch','tile'].includes(node.name.localName));
            fill.children.splice(fillMode < 0 ? fill.children.length : fillMode,0,rectangle);
        }
    }
    writeXlsxPartTree(entries,drawing.partPath,drawing.document);
    if (edit.anchor) applyXlsxSetDrawingAnchorEdit(entries,{...edit,anchor:edit.anchor});
    else parseXlsxWorksheetModel(entries,edit.sheetId);
}

export function applyXlsxSetShapeTextEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & {text:string}) {
    const { drawing, object } = objectEditingContext(entries, edit);
    const ns=drawing.root.name.namespaceUri;
    if(object.name.localName!=='sp'||getOoxmlAttribute(object,'','textlink'))
        throw new Error('仅支持直接编辑未链接的形状文字。');
    const dml=ns===strictSpreadsheetDrawing?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const prefix=ensureNamespace(drawing.root,'a',dml);
    const xdr=drawing.root.name.prefix;
    const value=edit.text;
    if(typeof value!=='string'||/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(value))
        throw new TypeError('请输入有效的对象文字。');
    let body=firstOoxmlElement(object,ns,'txBody');
    const art=body&&findOoxmlElements(body,dml,'prstTxWarp').length;
    if(typeof value!=='string'||value.length>(art?160:4096)||art&&/[\r\n\t]/u.test(value))
        throw new Error('请检查形状文字的长度与换行。');
    const node=(tag: string,children: OoxmlXmlNode[]=[])=>ooxmlElement(ooxmlName(prefix,tag,dml),[],children);
    if(!body) {
        body=ooxmlElement(ooxmlName(xdr,'txBody',ns),[],[node('bodyPr'),node('lstStyle')]);
        const ext=firstOoxmlElement(object,ns,'extLst');
        object.children.splice(ext?object.children.indexOf(ext):object.children.length,0,body);
    }
    const paragraphs=childOoxmlElements(body,dml,'p');
    const next=value.split(/\r\n?|\n/u).map((line,i)=>{
        const prior=paragraphs[i]??paragraphs.at(-1);
        if(!prior)return node('p',[node('r',[textElement(prefix,'t',dml,line)])]);
        const copy=cloneOoxmlNode(prior);
        const runs=childOoxmlElements(copy,dml,'r');
        const previous=runs.map(run=>firstOoxmlElement(run,dml,'t')?.children.map(text=>'value' in text?text.value:'').join('')??'');
        if(i<paragraphs.length&&previous.join('')===line)return copy;
        if(findOoxmlElements(copy,dml,'fld').length)throw new Error('动态字段不能改写为普通文本。');
        const pieces=Array.from(line);
        const text=(runs.length?runs:[node('r')]).map((run,index)=>{
            const count=index<runs.length-1?Array.from(itemAt(previous, index)).length:pieces.length;
            const t=textElement(prefix,'t',dml,pieces.splice(0,count).join(''));
            run.children=run.children.filter(n=>n.kind!=='element'||n.name.localName!=='t');
            run.children.push(t);
            return run;
        });
        copy.children=copy.children.filter(n=>n.kind!=='element'||!['br','r'].includes(n.name.localName));
        const end=firstOoxmlElement(copy,dml,'endParaRPr');
        copy.children.splice(end?copy.children.indexOf(end):copy.children.length,0,...text);
        return copy;
    });
    if(paragraphs.slice(next.length).some(p=>findOoxmlElements(p,dml,'fld').length))
        throw new Error('动态字段不能改写为普通文本。');
    body.children=body.children.filter(n=>n.kind!=='element'||!paragraphs.includes(n));
    body.children.push(...next);
    writeXlsxPartTree(entries,drawing.partPath,drawing.document);
}

export function applyXlsxSetDrawingAlternativeTextEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & {alt:string}) {
    validateText(edit.alt, 'drawing alternative text');
    const { drawing, object } = objectEditingContext(entries, edit);
    const properties = drawingObjectProperties(object);
    if (!properties) throw new Error('XLSX drawing alternative text is not editable for this object');
    setOoxmlAttribute(properties, ooxmlName('', 'descr', ''), edit.alt || undefined);
    writeXlsxPartTree(entries, drawing.partPath, drawing.document);
}

function objectEditingContext(entries: OoxmlArchiveEntries, edit: DrawingKey) {
    const context = drawingContext(entries, edit.sheetId);
    const target = parseXlsxWorksheetModel(entries, edit.sheetId).drawings.find(item => item.id === edit.drawingId);
    if (!target) throw new Error(`XLSX drawing was not found: ${edit.drawingId}`);
    const drawing = openDrawing(entries, context, target.drawingPartPath);
    const anchor = drawingAnchorById(drawing.root, target.numericId);
    const object = worksheetDrawingObject(anchor);
    if (!object) throw new Error('XLSX drawing object is not editable');
    return { context, target, drawing, object };
}

export function applyXlsxAddChartEdit(entries: Map<string, Uint8Array>, edit: AddChart, titleReference?: string) {
    return addChart(entries, edit, undefined, titleReference);
}

export function applyXlsxCopyChartEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & InsertTarget & {sourceSheetId:string}) {
    validateAnchor(edit.anchor);
    const before = snapshotXlsxPartState(entries);
    const source = drawingContext(entries,edit.sourceSheetId,true);
    const destination = drawingContext(entries,edit.sheetId);
    const target = chartOwnerDrawings(entries,source).find(item=>item.id===edit.drawingId);
    if (!target || !('chartPartPath' in target) || !target.chartPartPath) throw new Error('要复制的图表已不存在。');
    const sourceDrawing = openDrawing(entries,source,target.drawingPartPath);
    const anchor = drawingAnchorById(sourceDrawing.root,target.numericId);
    const frame = worksheetDrawingObject(anchor);
    if (frame?.name.localName!=='graphicFrame') throw new Error('此类型的图表不能作为可编辑对象复制。');
    const object = cloneOoxmlNode(frame);
    for (const owner of [anchor,sourceDrawing.root]) for (const attribute of owner.attributes) {
        if (attribute.name.namespaceUri===OOXML_NAMESPACE.xmlns
            && getOoxmlAttribute(object,OOXML_NAMESPACE.xmlns,attribute.name.localName)===undefined) {
            setOoxmlAttribute(object,attribute.name,attribute.value);
        }
    }
    const drawing = ensureDrawing(entries,destination);
    const properties = drawingObjectProperties(object);
    if (!properties) throw new Error('图表对象缺少绘图标识。');
    const id = nextDrawingId(drawing.root);
    const existing = new Set(findOoxmlElements(drawing.root,drawing.root.name.namespaceUri,'cNvPr')
        .map(node=>getOoxmlAttribute(node,'','name')?.toLocaleLowerCase('und')));
    let name = target.name;
    for (let suffix=2;existing.has(name.toLocaleLowerCase('und'));suffix++) name = target.name+' ('+suffix+')';
    setOoxmlAttribute(properties,ooxmlName('','id',''),String(id));
    setOoxmlAttribute(properties,ooxmlName('','name',''),name);
    const profile = source.inspection.profile;
    const sourceRelations = new Map(relationshipsFor(entries,sourceDrawing.partPath).map(relation=>[relation.id,relation]));
    const destinationRelations: {id:string}[] = [...relationshipsFor(entries,drawing.partPath)];
    const sourcePart = target.chartPartPath;
    const copiedPart = uniquePart(entries,path.posix.dirname(sourcePart),'chart-copy-','.xml');
    cloneXlsxPartGraph(entries,readXlsxPackageGraph(entries),sourcePart,copiedPart,path.posix.basename(copiedPart,'.xml'));
    qualifyStandaloneChartReferences(entries,copiedPart,source);
    const replacements = new Map<string,string>();
    const upsert: OoxmlRelationshipMutation[] = [];
    visitOoxmlElements({children:[object]},node=>{
        for (const attribute of node.attributes) {
            if (attribute.name.namespaceUri!==profile.relationshipAttributes) continue;
            const relation = sourceRelations.get(attribute.value);
            if (!relation) throw new Error('无法找到图表所需的部件关联。');
            if (!replacements.has(relation.id)) {
                const next = allocateRelationshipId(destinationRelations,'rIdChartCopy');
                const part = relation.resolvedTarget===sourcePart ? copiedPart : relation.resolvedTarget;
                const destination = relation.targetMode==='External' ? relation.target : relative(drawing.partPath,part);
                const copy = {id:next,type:relation.type,target:destination,targetMode:relation.targetMode};
                replacements.set(relation.id,next);
                destinationRelations.push(copy);
                upsert.push(copy);
            }
            const replacement = replacements.get(relation.id);
            if (replacement === undefined) throw new Error('Unbound XLSX drawing relationship');
            attribute.value = replacement;
        }
    });
    if (!upsert.some(relation=>relation.target===relative(drawing.partPath,copiedPart)))
        throw new Error('图表对象没有与图表部件建立关联。');
    updateOoxmlRelationships(entries,drawing.partPath,{upsert},xlsxPartDrafts(entries));
    appendDrawing(entries,drawing,edit.anchor,object);
    parseXlsxWorksheetModel(entries,edit.sheetId);
    return Object.freeze(diffXlsxPartState(before,entries));
}

function addChart(entries: Map<string, Uint8Array>, edit: AddChart, pivot: PivotChart | undefined, titleReference?: string) {
    validateText(edit.name, 'chart name');
    validateText(edit.title ?? '', 'chart title');
    if (!CHART_TYPES.has(edit.chartType))
        throw new TypeError(`XLSX chart type is unsupported: ${edit.chartType}`);
    validateAnchor(edit.anchor);
    if (edit.showPercentLabels !== undefined && (typeof edit.showPercentLabels !== 'boolean' || edit.chartType !== 'pie'))
        throw new TypeError('XLSX showPercentLabels requires a pie chart and a boolean value');
    const specs = [{ valuesFormula: edit.valuesFormula, ...optionalField('name', edit.seriesName), ...optionalField('nameFormula', edit.seriesNameFormula) }, ...(edit.extraSeries ?? [])];
    const expected = edit.chartType === 'stock' ? 3 : edit.chartType === 'combo' ? 2 : edit.chartType === 'pie' ? 1 : undefined;
    if (expected && specs.length !== expected) throw new Error(`XLSX ${edit.chartType} requires ${expected} series`);
    if (specs.length > 255) throw new RangeError('XLSX charts accept at most 255 series');
    const formulas = specs.map(series => series.valuesFormula);
    if (edit.categoriesFormula !== undefined) formulas.push(edit.categoriesFormula);
    for (const value of formulas) {
        if (typeof value !== 'string' || !value.trim() || /\[[^\]]+\]/u.test(value))
            throw new TypeError('XLSX chart series formulas must be non-external formulas');
    }
    const before = snapshotXlsxPartState(entries);
    const context = drawingContext(entries, edit.sheetId);
    const drawing = ensureDrawing(entries, context);
    const chartPart = uniquePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.workbook), 'charts'), 'chart', '.xml');
    const read = chartReferenceReader(entries, context);
    const categories = !pivot&&edit.categoriesFormula ? chartVector(read,edit.categoriesFormula) : undefined;
    const data = specs.map((spec, index) => {
        const values = pivot ? undefined : chartVector(read,spec.valuesFormula);
        if(categories && values?.length!==categories.length)throw new Error('图表分类与数值的点数必须一致。');
        const names = spec.nameFormula===undefined ? undefined : chartSeriesTitle(read,spec.nameFormula,spec.name);
        return {...spec,index,...optionalField('names', names),data:pivot?.data??omitUndefined({categories,values})};
    });
    const linkedTitle = titleReference && { formula: titleReference, ...optionalField('values', chartReferenceReader(entries, context)(titleReference)) };
    writeXlsxPartTree(entries, chartPart, chartDocument(context, edit, data, pivot, linkedTitle));
    updateOoxmlContentTypes(entries, { overrides: { [chartPart]: CHART_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    const relationships = relationshipsFor(entries, drawing.partPath);
    const relationshipId = allocateRelationshipId(relationships, 'rIdChart');
    updateOoxmlRelationships(entries, drawing.partPath, { upsert: [{ id: relationshipId,
        type: `${context.inspection.profile.documentRelationships}/chart`, target: relative(drawing.partPath, chartPart), targetMode: 'Internal' }] }, xlsxPartDrafts(entries));
    appendDrawing(entries, drawing, edit.anchor, createGraphicFrame(drawing, nextDrawingId(drawing.root), edit, relationshipId));
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

export function applyXlsxCreatePivotChartEdit(entries: Map<string, Uint8Array>, edit: Omit<AddChart,'valuesFormula'> & {cell:string}, workbookName: string) {
    const context = drawingContext(entries, edit.sheetId);
    const active = sheetAddress(edit.cell);
    const report = active && context.workbook.advancedData?.pivotTables.find(table => {
        const range = table.sourcePart === context.sheet.partPath && table.location && sheetRange(table.location.reference);
        return range && active.row >= range.start.row && active.row <= range.end.row
            && active.column >= range.start.column && active.column <= range.end.column;
    });
    if (!report || !workbookName || !report.dataFields.length || edit.chartType === 'scatter')
        throw new Error('XLSX PivotChart needs a selected worksheet PivotTable and a supported chart type');
    if (!report.location) throw new Error('The PivotTable has no result range');
    const range = sheetRange(report.location.reference);
    if (!range) throw new Error('Invalid PivotTable result range');
    const first = range.start.row + report.location.firstDataRow;
    const dataColumn = range.start.column + report.location.firstDataColumn;
    const rowItems = report.rowAxis?.items ?? [];
    const groupRows = new Set(rowItems.flatMap((item, index: number) => item.kind === 'data' || item.kind === 'default'
        && !((rowItems[index + 1]?.repeat ?? 0) > item.repeat) ? [index] : []));
    const last = Math.min(range.end.row, first + (Array.from(groupRows).at(-1) ?? -1));
    if (!groupRows.size || dataColumn > range.end.column || last < first)
        throw new Error('XLSX PivotChart has no displayed chart series');
    const sourceFormula = (column: number) => "'" + context.sheet.name.replaceAll("'", "''") + "'!$" + sheetColumn(column) + '$' + first
        + ':$' + sheetColumn(column) + '$' + last;
    const categoriesFormula = sourceFormula(range.start.column);
    const valuesFormula = sourceFormula(dataColumn);
    const captured = chartData(entries, context, categoriesFormula, valuesFormula);
    let lastCategory: string | number = '';
    const categories: (string | number)[] = [], values: number[] = [];
    for (const [index, value] of (captured.values ?? []).entries()) {
        lastCategory = captured.categories?.[index] ?? lastCategory;
        if (groupRows.has(index) && typeof value === 'number') {
            categories.push(lastCategory);
            values.push(value);
        }
    }
    if (!values.length) throw new Error('XLSX PivotChart numeric report values are unavailable');
    const format = Math.max(-1, ...report.chartFormats.map(item => item.chart ?? -1)) + 1;
    if (format > 0xffffffff) throw new RangeError('XLSX PivotChart format identifiers are full');
    const before = snapshotXlsxPartState(entries);
    addChart(entries, { ...edit, categoriesFormula, valuesFormula, seriesName: itemAt(report.dataFields, 0).name }, {
        source: `[${workbookName}]${context.sheet.name}!${report.name}`, format, data: { categories, values },
    });
    appendPivotChartFormat(entries, context, report.partPath, format);
    return Object.freeze(diffXlsxPartState(before, entries));
}

function chartOwnerDrawings(entries: OoxmlArchiveEntries,{sheet,inspection}: Owner) {
    if(sheet.kind!=='chartSheet')return parseXlsxWorksheetModel(entries,sheet.id).drawings;
    const root=firstOoxmlElement(readXlsxPartTree(entries,sheet.partPath),inspection.profile.spreadsheetml,'chartsheet');
    return parseXlsxWorksheetDrawings(entries,root,{
        stableSheetId:sheet.id,worksheetPart:sheet.partPath,spreadsheetNamespace:inspection.profile.spreadsheetml,
        relationshipAttributeNamespace:inspection.profile.relationshipAttributes,
        documentRelationshipNamespace:inspection.profile.documentRelationships,
    });
}

function chartEditingContext(entries: OoxmlArchiveEntries, edit: DrawingKey, context = drawingContext(entries, edit.sheetId),
    drawings = chartOwnerDrawings(entries,context)) {
    const drawing = drawings.find(item => item.id === edit.drawingId && item.kind === 'chart');
    if (!drawing || !('chartPartPath' in drawing) || !drawing.chartPartPath) throw new Error('XLSX chart was not found in the worksheet');
    const part = drawing.chartPartPath;
    const document = readXlsxPartTree(entries, part);
    const root = document.children.find(element => element.kind === 'element');
    const ns = root?.name.namespaceUri;
    if (!root || ns !== OOXML_NAMESPACE.chart && ns !== OOXML_NAMESPACE.strictChart)
        throw new Error('XLSX chart series editing requires a classic DrawingML chart');
    const area = findOoxmlElements(root, ns, 'plotArea')[0];
    if (!area) throw new Error('XLSX chart plot area is missing');
    if(chartMask(root,ns))restoreChartSources(root,area,ns);
    else if(findOoxmlElements(area,chart2012,'ser').length||findOoxmlElements(area,chart2012,'fullRef').length){
        const {hiddenSeries,hiddenCategories:excluded,unionHint}=importNativeChartFilter(area);
        let hiddenCategories=excluded;
        const flag=firstOoxmlElement(requiredDrawingChild(root,ns,'chart'),ns,'plotVisOnly');
        if(unionHint&&!['0','false'].includes(getOoxmlAttribute(flag,'','val')??'')){
            const {visible}=chartSourcePositions(entries,context,itemAt(unionHint, 0).full,true,new Map<string, ReturnType<typeof sheetAxes>>())??{};
            hiddenCategories=resolveChartExclusions(excluded,unionHint,chartReferenceReader(entries,context),visible);
        }
        if(hiddenSeries.length||hiddenCategories.length){
            const descriptor={root,area,ns,prefix:root.name.prefix,context};
            // Some External versions emit grouping="none" for unstacked columns.
            // Normalize this non-schema token only when editing that plot.
            for(const plot of childOoxmlElements(area,ns)){
                if(!['barChart','bar3DChart'].includes(plot.name.localName))continue;
                const grouping=firstOoxmlElement(plot,ns,'grouping');
                if(grouping&&getOoxmlAttribute(grouping,'','val')==='none')
                    setOoxmlAttribute(grouping,ooxmlName('','val',''),'clustered');
            }
            // Native chart caches are compacted to displayed points. Refill
            // the draft from local cells before another edit (even a title
            // change) projects the same exclusions a second time.
            if(!firstOoxmlElement(root,ns,'pivotSource'))
                populateChartCaches(descriptor,chartReferenceReader(entries,context));
            projectChartPointIndices(entries,descriptor,undefined,new Set(hiddenCategories));
            editChartSelection(descriptor,{series:hiddenSeries,categories:hiddenCategories});
        }
    }
    return { context, part, document, root, ns, area, prefix: ensureNamespace(root, 'c', ns) };
}

export function applyXlsxChartPresentationEdit(entries: Map<string, Uint8Array>, edit: ChartChange) {
    const chart = chartEditingContext(entries, edit);
    if(edit.kind==='sheet.setChartElements')editChartElements(chart,edit);
    else if(edit.kind==='sheet.setChartTitle')editChartTitle(chart,edit.title);
    else if(edit.kind==='sheet.setChartSource')editChartSource(entries,chart,edit);
    else if(edit.kind==='sheet.setChartSelection'){
        editChartSelection(chart,edit);
        // A foreign chart may cache just the previously visible points. Expand
        // the cache from AST sheet values before applying the new selection.
        if(!firstOoxmlElement(chart.root,chart.ns,'pivotSource')&&
            refreshChartCaches(entries,chart,chartReferenceReader(entries,chart.context)))return;
    }
    else if(edit.kind==='sheet.setChartAppearance'){
        editChartAppearance(chart,edit);
        if(edit.pointIndex!==undefined&&!firstOoxmlElement(chart.root,chart.ns,'pivotSource')){
            projectChartPointIndices(entries,chart,edit.seriesIndex);
            const read=chartReferenceReader(entries,chart.context);
            if(refreshChartCaches(entries,chart,read,true))return;
        }
    }
    else {
        if(edit.kind==='sheet.setChartDataLabels'&&edit.pointIndex!==undefined){
            const {area,ns}=chart;
            const source=findOoxmlElements(area,ns,'ser').find(s=>Number(getOoxmlAttribute(firstOoxmlElement(s,ns,'idx'),'','val'))===edit.seriesIndex);
            if(!Number.isInteger(edit.pointIndex)||edit.pointIndex<0||!source||edit.pointIndex>=chartPointCount(source,ns))
                throw new Error('请选择有效的数据点。');
        }
        editChartPresentation(chart, edit);
    }
    if(edit.kind==='sheet.setChartDisplay')projectChartPointIndices(entries,chart);
    writeChartPart(entries, chart.part, chart.document);
}

export function applyXlsxRefreshChartCachesEdit(entries: Map<string, Uint8Array>, edit: DrawingKey) {
    const chart = chartEditingContext(entries, edit);
    const { context, root, ns } = chart;
    if (firstOoxmlElement(root, ns, 'pivotSource')) throw new Error('Refresh this chart through its PivotTable');
    if (!refreshChartCaches(entries, chart, chartReferenceReader(entries, context))) {
        throw new Error('The chart has no supported local worksheet references to refresh');
    }
}

export function updateLinkedChartCaches(entries: Map<string, Uint8Array>,edit: DrawingKey & {values:ReadonlyMap<string,ChartValues>}){
    const chart=chartEditingContext(entries,edit,drawingContext(entries,edit.sheetId,true));
    refreshChartCaches(entries,chart,(formula: string)=>edit.values.get(formula));
}

export function applyXlsxRefreshWorksheetChartsEdit(entries: Map<string, Uint8Array>, edit: {sheetId:string}) {
    const context = drawingContext(entries, edit.sheetId);
    const drawings = parseXlsxWorksheetModel(entries, edit.sheetId).drawings;
    const valuesOf = chartReferenceReader(entries, context);
    let refreshed = 0;
    for (const drawing of drawings) {
        if (drawing.chart?.format !== 'classic' || drawing.chart.pivotSource) continue;
        const chart = chartEditingContext(entries, { ...edit, drawingId: drawing.id }, context, drawings);
        refreshed += refreshChartCaches(entries, chart, valuesOf);
    }
    if (!refreshed) throw new Error('No local worksheet chart sources can be refreshed');
}

export function refreshChartCaches(entries: Map<string, Uint8Array>, chart: ChartCache, valuesOf: ChartReader,missingOnly=false) {
    const refreshed=populateChartCaches(chart,valuesOf,missingOnly);
    if(refreshed)writeChartPart(entries,chart.part,chart.document);
    return refreshed;
}

function populateChartCaches({root,ns,prefix}: Pick<ChartCache,'root'|'ns'|'prefix'>,valuesOf: ChartReader,missingOnly=false){
    const referenceType = new Map([['numRef','numCache'],['strRef','strCache']]);
    let refreshed = 0;
    for (const [type, cacheType] of referenceType) {
        for (const reference of findOoxmlElements(root, ns, type)) {
            const source = firstOoxmlElement(reference, ns, 'f');
            const formula = source?.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('');
            const existing=firstOoxmlElement(reference,ns,cacheType);
            if(missingOnly&&existing&&childOoxmlElements(existing,ns,'pt').length)continue;
            const values = formula && valuesOf(formula, true);
            if (!source || !values) continue;
            let cache = existing;
            if (!cache) {
                cache = ooxmlElement(ooxmlName(prefix, cacheType, ns));
                reference.children.splice(reference.children.indexOf(source) + 1, 0, cache);
            }
            const node = (local: string, attrs: OoxmlXmlAttribute[] = [], children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName(prefix, local, ns), attrs, children);
            const numeric = type === 'numRef';
            const format = numeric && (firstOoxmlElement(cache, ns, 'formatCode') ?? textElement(prefix, 'formatCode', ns, 'General'));
            const previousPoints = new Map(childOoxmlElements(cache, ns, 'pt')
                .map(point => [Number(getOoxmlAttribute(point, '', 'idx')), point]));
            const points = values.flatMap((value,index) => {
                if (value === undefined || value === '' || numeric && typeof value !== 'number') return [];
                const old = previousPoints.get(index);
                const visible = textElement(prefix, 'v', ns, String(value));
                if (!old) return [node('pt', [unqualified('idx', index)], [visible])];
                const oldValue = firstOoxmlElement(old,ns,'v');
                const position = oldValue ? old.children.indexOf(oldValue) : 0;
                old.children.splice(position,oldValue ? 1 : 0,visible);
                return [old];
            });
            const remainder = cache.children.filter(item => item.kind !== 'element' || item.name.namespaceUri !== ns
                || !['formatCode','ptCount','pt'].includes(item.name.localName));
            cache.children = [...(format ? [format] : []),node('ptCount',[unqualified('val',values.length)]),...points,...remainder];
            refreshed++;
        }
    }
    return refreshed;
}

export function applyXlsxUpdateChartSeriesEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & {seriesIndex:number;remove?:boolean;categoriesFormula?:string;valuesFormula?:string;seriesName?:string;seriesNameFormula?:string}) {
    const { context, part, document, root, ns, area, prefix } = chartEditingContext(entries, edit);
    const candidates = area ? findOoxmlElements(area, ns, 'ser').filter(series =>
        Number(getOoxmlAttribute(firstOoxmlElement(series, ns, 'idx'), '', 'val')) === edit.seriesIndex) : [];
    if (candidates.length !== 1) throw new Error('XLSX chart series identifier must be unique');
    const series = itemAt(candidates, 0);
    if (edit.remove !== undefined && typeof edit.remove !== 'boolean')
        throw new TypeError('XLSX chart series remove must be boolean');
    if (edit.remove === true) {
        if (edit.categoriesFormula !== undefined || edit.valuesFormula !== undefined || edit.seriesName !== undefined || edit.seriesNameFormula !== undefined)
            throw new Error('XLSX cannot change and remove the same series');
        if (firstOoxmlElement(root, ns, 'pivotSource') || findOoxmlElements(root, ns, 'legendEntry').length)
            throw new Error('XLSX chart uses a pivot source or explicit legend indices');
        const plots = childOoxmlElements(area, ns).filter(node => node.name.localName.endsWith('Chart'));
        const plot = plots.find(node => node.children.includes(series));
        const all = plots.flatMap(node => childOoxmlElements(node, ns, 'ser'));
        if (!plot || all.length < 2) throw new Error('XLSX chart needs at least one remaining series');
        const order = (node: OoxmlXmlElement) => Number(getOoxmlAttribute(firstOoxmlElement(node, ns, 'order'), '', 'val'));
        const orders = all.map(order);
        if (new Set(orders).size !== all.length || !orders.every(value => Number.isInteger(value) && value >= 0))
            throw new Error('XLSX chart series order must be unique');
        // Keep series IDs stable for extension references. Drop just the axes
        // unique to the removed plot and never leave a dangling crossAx.
        if (childOoxmlElements(plot, ns, 'ser').length === 1) {
            const ids = (node: OoxmlXmlElement) => childOoxmlElements(node, ns, 'axId').map(id => getOoxmlAttribute(id, '', 'val'));
            const retained = new Set(plots.filter(node => node !== plot).flatMap(ids));
            const obsolete = new Set(ids(plot).filter(id => !retained.has(id)));
            const drop = new Set([plot]);
            for (const axis of childOoxmlElements(area, ns).filter(node => node.name.localName.endsWith('Ax'))) {
                if (obsolete.has(ids(axis)[0])) drop.add(axis);
                else if (childOoxmlElements(axis, ns, 'crossAx').some(id => obsolete.has(getOoxmlAttribute(id, '', 'val'))))
                    throw new Error('XLSX remaining axes still reference the removed plot');
            }
            area.children = area.children.filter(node => node.kind!=='element'||!drop.has(node));
        } else plot.children.splice(plot.children.indexOf(series), 1);
        all.filter(node => node !== series).sort((a, b) => order(a) - order(b)).forEach((item, index) => {
            setOoxmlAttribute(requiredDrawingChild(item, ns, 'order'), ooxmlName('', 'val', ''), String(index));
        });
        writeChartPart(entries, part, document);
        return;
    }
    const categoryKey = firstOoxmlElement(series, ns, 'yVal') ? 'xVal' : 'cat';
    const valueKey = categoryKey === 'xVal' ? 'yVal' : 'val';
    const hasRangeEdit = edit.categoriesFormula !== undefined || edit.valuesFormula !== undefined;
    if (hasRangeEdit && firstOoxmlElement(root, ns, 'pivotSource'))
        throw new Error('XLSX PivotChart sources are defined by their PivotTable');
    const replace = (old: OoxmlXmlElement, next: OoxmlXmlElement) => series.children.splice(series.children.indexOf(old), 1, next);
    if (hasRangeEdit) {
        const categories = firstOoxmlElement(series, ns, categoryKey);
        const values = firstOoxmlElement(series, ns, valueKey);
        if (!values) throw new Error('XLSX chart series has no editable value references');
        const wrapped = (source: OoxmlXmlElement | undefined, kind: string) => {
            const ref = source && firstOoxmlElement(source, ns, kind);
            return ref && firstOoxmlElement(ref, ns, 'f');
        };
        const categoryType = categoryKey === 'xVal' || categories && firstOoxmlElement(categories, ns, 'numRef') ? 'numRef' : 'strRef';
        const oldFormula = (element: OoxmlXmlElement | undefined) => element?.children.filter(child => child.kind === 'text' || child.kind === 'cdata')
            .map(child => child.value).join('');
        const categoriesFormula = edit.categoriesFormula ?? oldFormula(wrapped(categories, categoryType));
        const valuesFormula = edit.valuesFormula ?? oldFormula(wrapped(values, 'numRef'));
        const read=chartReferenceReader(entries,context);
        const labels=categories||categoriesFormula!==undefined?chartVector(read,categoriesFormula):undefined;
        const numbers=chartVector(read,valuesFormula);
        // A category chart has independent label and value references. An
        // endpoint drag changes just one of them. Explicit pairs and XY data
        // must still identify corresponding points.
        const paired = categoryKey === 'xVal' ||
            (edit.categoriesFormula !== undefined && edit.valuesFormula !== undefined);
        if (paired && labels && labels.length !== numbers.length)
            throw new Error('图表分类与数值的点数必须一致。');
        function rebind(owner: OoxmlXmlElement,kind: string,formula: string,next: ChartValues|undefined){
            const prior=wrapped(owner,kind);
            if(!prior)throw new Error('图表系列没有可更新的单一区域引用。');
            prior.children=textElement(prefix,'f',ns,formula).children;
            // Keep per-point formatting, number format and producer extensions.
            populateChartCaches({root:owner,ns,prefix},()=>next);
        }
        if (edit.categoriesFormula !== undefined) {
            if (categories) rebind(categories,categoryType,edit.categoriesFormula,labels);
            else series.children.splice(series.children.indexOf(values),0,
                referenceElement(ns,categoryKey,categoryType,edit.categoriesFormula,labels,prefix));
        }
        if (edit.valuesFormula !== undefined) rebind(values,'numRef',edit.valuesFormula,numbers);
    }
    if (edit.seriesName !== undefined || edit.seriesNameFormula!==undefined) {
        const linked=edit.seriesNameFormula===undefined ? undefined :
            chartSeriesTitle(chartReferenceReader(entries,context),edit.seriesNameFormula,edit.seriesName);
        let name: OoxmlXmlElement;
        const old = firstOoxmlElement(series, ns, 'tx');
        if (linked && edit.seriesNameFormula !== undefined) name = referenceElement(ns,'tx','strRef',edit.seriesNameFormula,linked,prefix);
            else {
            validateText(edit.seriesName, 'chart series name');
            name = ooxmlElement(ooxmlName(prefix, 'tx', ns), [], [textElement(prefix, 'v', ns, edit.seriesName)]);
        }
        if (old) replace(old, name);
        else {
            const order = requiredDrawingChild(series, ns, 'order');
            series.children.splice(series.children.indexOf(order) + 1, 0, name);
        }
    }
    writeChartPart(entries, part, document);
}

const convertiblePlots = new Set(['stockChart','pie3DChart','doughnutChart','ofPieChart','barChart', 'lineChart', 'areaChart', 'pieChart', 'radarChart']);
const commonSeriesChildren = new Set(['idx', 'order', 'tx', 'spPr', 'dPt', 'dLbls', 'cat', 'val', 'extLst']);

export function applyXlsxSetChartTypeEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & ChartOptions & {chartType:string}) {
    const { part, document, area, ns, prefix } = chartEditingContext(entries, edit);
    const plots = childOoxmlElements(area, ns).filter(element => element.name.localName.endsWith('Chart'));
    const next = CHART_TYPES.get(edit.chartType);
    if (!next) throw new Error('Unsupported XLSX chart type');
    const count=plots.reduce((sum,p)=>sum+childOoxmlElements(p,ns,'ser').length,0);
    if(next==='stockChart'&&count!==3)throw new Error('股价图需要最高、最低和收盘三个系列。');
    if(edit.pieVariant!==undefined&&(next!=='pieChart'||!['standard','3d','ring','pie','bar'].includes(edit.pieVariant)))
      throw new Error('饼图子类型无效。');
    if(edit.grouping!==undefined&&(!['barChart','lineChart','areaChart'].includes(next)||
        !['standard','clustered','stacked','percentStacked'].includes(edit.grouping)))
      throw new Error('分组方式与图表类型不匹配。');
    if(edit.markers!==undefined&&(next!=='lineChart'||typeof edit.markers!=='boolean'))throw new Error('折线标记设置无效。');
    const analysis = ['trendline', 'errBars'].flatMap(key => findOoxmlElements(area, ns, key));
    if (analysis.length && !['lineChart', 'areaChart', 'barChart', 'scatterChart'].includes(next))
        throw new Error('请先移除目标图表不支持的趋势线或误差线。');
    if(edit.chartType==='scatter'||edit.chartType==='combo'||plots.some(p=>p.name.localName==='scatterChart')||plots.length===2){
        const allowed=new Set([...convertiblePlots,'scatterChart']);
        const source=plots.flatMap(p=>childOoxmlElements(p,ns,'ser'));
        if(!allowed.has(next)||plots.length>2||!source.length||plots.some(p=>!allowed.has(p.name.localName))||
          edit.chartType==='combo'&&source.length!==2||next==='pieChart'&&source.length!==1)
            throw new Error('所选图表类型与系列数量不匹配。');
        const context=drawingContext(entries,edit.sheetId);
        const read=chartReferenceReader(entries,context);
        const scatter=next==='scatterChart';
        const updated=source.map(item=>{
            const clone=cloneOoxmlNode(item);
            const category=firstOoxmlElement(item,ns,'cat')??firstOoxmlElement(item,ns,'xVal');
            const value=firstOoxmlElement(item,ns,'val')??firstOoxmlElement(item,ns,'yVal');
            const formula=(node: OoxmlXmlElement | undefined)=>node&&findOoxmlElements(node,ns,'f')[0]?.children.filter(n=>n.kind==='text'||n.kind==='cdata').map(n=>n.value).join('');
            const x=formula(category),y=formula(value);
            if(!y||scatter&&!x)throw new Error('需要引用工作表中已有的数值区域。');
            const labels=x?read(x,true):undefined;
            if(scatter&&(!labels?.length||!labels.some((v)=>typeof v==='number')||labels.some((v)=>v!=null&&typeof v!=='number')))
                throw new Error('散点图的 X 轴需要数值区域。');
            if (!scatter && childOoxmlElements(clone, ns, 'errBars').some(bar =>
                getOoxmlAttribute(firstOoxmlElement(bar,ns,'errDir'),'','val')==='x'))
                throw new Error('目标图表不能保留横向误差线。');
            clone.children=clone.children.filter(n=>n.kind==='element'&&['idx','order','tx','spPr','dPt','dLbls','trendline','errBars'].includes(n.name.localName));
            if(x)clone.children.push(referenceElement(ns,scatter?'xVal':'cat',scatter?'numRef':'strRef',x,labels,prefix));
            clone.children.push(referenceElement(ns,scatter?'yVal':'val','numRef',y,read(y,true),prefix));
            return clone;
        });
        const added=edit.chartType==='combo'?[chartPlot(ns,prefix,'bar',updated.slice(0,1)),chartPlot(ns,prefix,'line',updated.slice(1))]:
            [chartPlot(ns,prefix,edit.chartType,updated,undefined,edit)];
        const horizontal=edit.chartType==='horizontalBar';
        if(next!=='pieChart')added.push(axis(ns,scatter?'valAx':'catAx','100001','100002',horizontal?'l':'b',prefix),
          axis(ns,'valAx','100002','100001',horizontal?'b':'l',prefix));
        const start=area.children.indexOf(itemAt(plots, 0));
        area.children=area.children.filter(n=>(n.kind!=='element'||!plots.includes(n))&&!(n.kind==='element'&&['valAx','catAx','dateAx','serAx'].includes(n.name.localName)));
        area.children.splice(start,0,...added);
        writeChartPart(entries,part,document);
        return;
    }
    if (plots.length !== 1 || !convertiblePlots.has(itemAt(plots, 0).name.localName) || !convertiblePlots.has(next) || edit.chartType === 'combo')
        throw new Error('XLSX chart type conversion needs a single compatible category chart');
    const source = itemAt(plots, 0);
    const series = childOoxmlElements(source, ns, 'ser');
    if (next === 'pieChart' && series.length > 1) throw new Error('XLSX pie chart needs one data series');
    const retain = new Set(commonSeriesChildren);
    if (next === 'lineChart' && edit.markers===undefined || ['stockChart','radarChart'].includes(next)) retain.add('marker');
    if (['lineChart', 'areaChart', 'barChart'].includes(next)) { retain.add('trendline'); retain.add('errBars'); }
    if (next === 'lineChart') retain.add('smooth');
    if (next === source.name.localName) for (const member of ['pictureOptions', 'invertIfNegative', 'shape', 'explosion']) retain.add(member);
    const changed = series.map(item => ({ ...item, children: item.children.filter(node => node.kind !== 'element'
        || node.name.namespaceUri !== ns || retain.has(node.name.localName)) }));
    const axes = childOoxmlElements(area, ns).filter(element => ['catAx', 'dateAx', 'valAx', 'serAx'].includes(element.name.localName));
    const ids = childOoxmlElements(source, ns, 'axId').map(item => getOoxmlAttribute(item, '', 'val'));
    const plot = chartPlot(ns, prefix, edit.chartType, changed, ids.length === 2 && ids.every(id=>id!==undefined) ? ids : undefined,edit);
    if (plot.name.localName === source.name.localName) {
        const grouping=firstOoxmlElement(source,ns,'grouping');
        if(grouping&&edit.grouping)setOoxmlAttribute(grouping,ooxmlName('','val',''),edit.grouping);
        if(next==='barChart'&&edit.grouping){
            const overlap=firstOoxmlElement(source,ns,'overlap');
            const stacked=edit.grouping!=='clustered';
            if(overlap)setOoxmlAttribute(overlap,ooxmlName('','val',''),String(stacked?100:0)+(ns===OOXML_NAMESPACE.strictChart?'%':''));
            else if(stacked){
                const at=source.children.findIndex(n=>n.kind==='element'&&['serLines','axId','extLst'].includes(n.name.localName));
                source.children.splice(at<0?source.children.length:at,0,requiredDrawingChild(plot,ns,'overlap'));
            }
        }
        if(next==='lineChart'&&typeof edit.markers==='boolean'){
            for(const [i,current] of series.entries())source.children.splice(source.children.indexOf(current),1,itemAt(changed, i));
            const marker=firstOoxmlElement(source,ns,'marker');
            if(marker)setOoxmlAttribute(marker,ooxmlName('','val',''),edit.markers?'1':'0');
        }
        if(plot.name.localName==='ofPieChart'&&edit.pieVariant){
            const ofPie=firstOoxmlElement(source,ns,'ofPieType');
            if(ofPie)setOoxmlAttribute(ofPie,ooxmlName('','val',''),edit.pieVariant);
        }
        const direction = firstOoxmlElement(plot, ns, 'barDir');
        const existing = firstOoxmlElement(source, ns, 'barDir');
        if (direction && existing) setOoxmlAttribute(existing, ooxmlName('', 'val', ''), getOoxmlAttribute(direction, '', 'val'));
    } else {
        area.children.splice(area.children.indexOf(source), 1, plot);
    }
    const horizontal = edit.chartType === 'horizontalBar';
    if (next === 'pieChart') area.children = area.children.filter(element => element.kind!=='element'||!axes.includes(element));
    else if (!axes.length) area.children.splice(area.children.indexOf(plot) + 1, 0,
        axis(ns, 'catAx', '100001', '100002', horizontal ? 'l' : 'b', prefix),
        axis(ns, 'valAx', '100002', '100001', horizontal ? 'b' : 'l', prefix));
    else for (const item of axes) {
        const position = firstOoxmlElement(item, ns, 'axPos');
        if (position) setOoxmlAttribute(position, ooxmlName('', 'val', ''), (item.name.localName === 'valAx') === horizontal ? 'b' : 'l');
    }
    writeChartPart(entries, part, document);
}

export function applyXlsxSetChartCategoryAxisEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & {categoryAxis:string}) {
    const { context, part, document, area, ns, prefix } = chartEditingContext(entries, edit);
    const useDate = edit.categoryAxis === 'date';
    if (!useDate && edit.categoryAxis !== 'category') throw new Error('XLSX chart category axis type is invalid');
    const axes = childOoxmlElements(area, ns).filter(item => ['catAx', 'dateAx'].includes(item.name.localName));
    if (axes.length !== 1) throw new Error('XLSX chart has no unique category axis');
    const axis = itemAt(axes, 0);
    if ((axis.name.localName === 'dateAx') === useDate) return;
    const categoryGroups = findOoxmlElements(area, ns, 'cat');
    if (useDate && !categoryGroups.length) throw new Error('XLSX date axis requires numeric worksheet dates');
    for (const category of categoryGroups) {
        const ref = childOoxmlElements(category, ns).find(element => ['strRef', 'numRef'].includes(element.name.localName));
        const formula = ref && firstOoxmlElement(ref, ns, 'f')?.children.map(item => 'value' in item?item.value:'').join('');
        if (!formula || /\[[^\]]+\]/u.test(formula)) throw new Error('XLSX date axis requires local worksheet category cell references');
        const value = chartData(entries, context, formula, formula).categories;
        const numeric = useDate ? (value ?? []).map(item => typeof item === 'number' && Number.isFinite(item) ? item : undefined) : value;
        if (useDate && (!numeric?.some(item => item !== undefined) || !value || value.some((item, index) =>
            item != null && item !== '' && numeric[index] === undefined))) throw new Error('XLSX date axis requires numeric worksheet dates');
        category.children = referenceElement(ns, 'cat', useDate ? 'numRef' : 'strRef', formula, numeric, prefix).children;
    }
    configureChartCategoryAxis(axis, ns, prefix, useDate);
    writeChartPart(entries, part, document);
}

export function applyXlsxSetChartTrendlineEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & {seriesIndex:number;trendType?:string;forward?:number;period?:number;displayEquation?:boolean}) {
    const { context, part, document, area, ns, prefix } = chartEditingContext(entries, edit);
    if (edit.displayEquation !== undefined && typeof edit.displayEquation !== 'boolean') throw new Error('Invalid XLSX trendline equation visibility');
    const plotted = ['barChart', 'lineChart', 'areaChart', 'scatterChart'];
    const series = childOoxmlElements(area, ns).filter(element => plotted.includes(element.name.localName))
        .flatMap(plot => childOoxmlElements(plot, ns, 'ser')).filter(series =>
            Number(getOoxmlAttribute(firstOoxmlElement(series, ns, 'idx'), '', 'val')) === edit.seriesIndex);
    if (series.length !== 1) throw new Error('XLSX trendline requires one compatible data series');
    const node = (local: string, val: number | string | undefined, children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName(prefix, local, ns), val === undefined ? [] : [unqualified('val', val)], children);
    const source = itemAt(series, 0);
    const type=edit.trendType??'linear';
    if(!['linear','exp','movingAvg'].includes(type))throw new Error('不支持的趋势线类型。');
    if(edit.forward!==undefined&&(!Number.isFinite(edit.forward)||edit.forward<0||edit.forward>1000||type!=='linear'))
      throw new Error('请输入 0 到 1000 的预测周期。');
    const period=edit.period??2;
    if(type==='movingAvg'&&(!Number.isInteger(period)||period<2||period>255||period>chartPointCount(source,ns)))
      throw new Error('移动平均周期必须在 2 至 255 之间且不大于数据点数量。');
    if(type==='exp'){
        const values=firstOoxmlElement(source,ns,'val')??firstOoxmlElement(source,ns,'yVal');
        if (!values) throw new Error('Missing XLSX trendline data');
        const formula=findOoxmlElements(values,ns,'f')[0]?.children.map(c=>'value' in c?c.value:'').join('');
        const points=(formula&&chartReferenceReader(entries,context)(formula,true,true)?.filter(p=>p!=null))||
          findOoxmlElements(values,ns,'v').map(n=>Number(n.children.map(c=>'value' in c?c.value:'').join('')));
        if(points.length<2||points.some(p=>typeof p!=='number'||!Number.isFinite(p)||p<=0))throw new Error('指数趋势线需要至少两个正数。');
    }
    const lines = childOoxmlElements(source, ns, 'trendline').filter(item => getOoxmlAttribute(firstOoxmlElement(item, ns, 'trendlineType'), '', 'val') === type);
    if (lines.length > 1) throw new Error('XLSX trendline edit needs a unique matching trendline');
    let [line] = lines;
    if (!line) {
        line = node('trendline', undefined, [node('trendlineType', type)]);
        const tail = new Set(['errBars', 'cat', 'val', 'xVal', 'yVal', 'smooth', 'shape', 'extLst']);
        const index = source.children.findIndex(element => element.kind === 'element' && element.name.namespaceUri === ns && tail.has(element.name.localName));
        source.children.splice(index < 0 ? source.children.length : index, 0, line);
    }
    const parameter=(name: string,value: number)=>{
        const current=firstOoxmlElement(line,ns,name);
        if(current)line.children.splice(line.children.indexOf(current),1);
        const after=['backward','intercept','dispRSqr','dispEq','trendlineLbl','extLst'];
        const offset=line.children.findIndex(n=>n.kind==='element'&&after.includes(n.name.localName));
        line.children.splice(offset<0?line.children.length:offset,0,node(name,value));
    };
    if(type==='movingAvg')parameter('period',period);
    if(edit.forward!==undefined)parameter('forward',edit.forward);
    if (typeof edit.displayEquation === 'boolean') {
        const equation = node('dispEq', Number(edit.displayEquation));
        const existing = firstOoxmlElement(line, ns, 'dispEq');
        if (existing) line.children.splice(line.children.indexOf(existing), 1, equation);
        else {
            const index = line.children.findIndex(element => element.kind === 'element' && element.name.namespaceUri === ns
                && ['trendlineLbl', 'extLst'].includes(element.name.localName));
            line.children.splice(index < 0 ? line.children.length : index, 0, equation);
        }
    }
    writeChartPart(entries, part, document);
}

function configureChartCategoryAxis(axis: OoxmlXmlElement, ns: string, prefix: string, useDate: boolean) {
    axis.name = ooxmlName(prefix, useDate ? 'dateAx' : 'catAx', ns);
    const removed = new Set(useDate ? ['lblAlgn', 'tickLblSkip', 'tickMarkSkip', 'noMultiLvlLbl']
        : ['baseTimeUnit', 'majorUnit', 'majorTimeUnit', 'minorUnit', 'minorTimeUnit']);
    axis.children = axis.children.filter(element => element.kind !== 'element' || element.name.namespaceUri !== ns || !removed.has(element.name.localName));
    const existing = firstOoxmlElement(axis, ns, 'numFmt');
    if (!useDate) {
        if (existing) axis.children.splice(axis.children.indexOf(existing), 1);
        return;
    }
    const format = ooxmlElement(ooxmlName(prefix, 'numFmt', ns), [unqualified('formatCode', 'yyyy-mm-dd'), unqualified('sourceLinked', 0)]);
    if (existing) axis.children.splice(axis.children.indexOf(existing), 1, format);
    else {
        const after = new Set(['majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx']);
        const index = axis.children.findIndex(element => element.kind === 'element' && element.name.namespaceUri === ns && after.has(element.name.localName));
        axis.children.splice(index < 0 ? axis.children.length : index, 0, format);
    }
    if (!firstOoxmlElement(axis, ns, 'baseTimeUnit')) {
        const tail = new Set(['majorUnit', 'majorTimeUnit', 'minorUnit', 'minorTimeUnit', 'extLst']);
        const index = axis.children.findIndex(element => element.kind === 'element' && element.name.namespaceUri === ns && tail.has(element.name.localName));
        axis.children.splice(index < 0 ? axis.children.length : index, 0,
            ooxmlElement(ooxmlName(prefix, 'baseTimeUnit', ns), [unqualified('val', 'days')]));
    }
}

function appendPivotChartFormat(entries: Map<string, Uint8Array>, context: Context, part: string, format: number) {
    const ns = context.inspection.profile.spreadsheetml;
    const document = readXlsxPartTree(entries, part);
    const root = document.children.find(element => element.kind === 'element');
    if (!root) throw new Error('Missing XLSX pivot chart root');
    const node = (local: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName(root.name.prefix, local, ns), attributes, children);
    let formats = firstOoxmlElement(root, ns, 'chartFormats');
    if (!formats) {
        formats = node('chartFormats');
        const next = new Set(['pivotHierarchies', 'pivotTableStyleInfo', 'filters', 'rowHierarchiesUsage', 'colHierarchiesUsage', 'extLst']);
        const index = root.children.findIndex(element => element.kind === 'element' && element.name.namespaceUri === ns && next.has(element.name.localName));
        root.children.splice(index < 0 ? root.children.length : index, 0, formats);
    }
    formats.children.push(node('chartFormat', [unqualified('chart', format), unqualified('format', 0), unqualified('series', 1)],
        [node('pivotArea', [unqualified('dataOnly', 1)])]));
    setOoxmlAttribute(formats, ooxmlName('', 'count', ''), String(childOoxmlElements(formats, ns, 'chartFormat').length));
    writeXlsxPartTree(entries, part, document);
}

// Keep an alternate form shape in the same active branch as the reader.
// A fallback can use the same drawing ID, so never search across branches.
function formAnchorParent(root: OoxmlXmlElement,target: XlsxWorksheetDrawing) {
    // A radio with an ambiguous owner can resolve it by moving. The
    // worksheet binding checks the source's read-only and macro flags.
    if (target.hidden || !target.control || target.control.disabled)
        throw Error('隐藏或停用的控件不能移动。');
    const controls=new Map([[target.control.id,target.control]]);
    for (const owner of childOoxmlElements(root,OOXML_NAMESPACE.markupCompatibility,'AlternateContent')) {
        const anchor=controlChoice(root,owner,controls);
        if (anchor) return childOoxmlElements(owner).find(choice=>choice.children.includes(anchor));
    }
    return root;
}

export function applyXlsxSetDrawingAnchorEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & InsertTarget & {columnDigitWidth?:number}) {
    const before = snapshotXlsxPartState(entries);
    const context = drawingContext(entries, edit.sheetId);
    const model = parseXlsxWorksheetModel(entries, edit.sheetId);
    const target = model?.drawings.find(({ id }) => id === edit.drawingId);
    if (!target)
        throw new Error(`XLSX drawing was not found: ${edit.drawingId}`);
    if (target.kind!=='attachment' && model.embeddedObjects?.some(item=>item.shapeId===target.numericId))
        throw new Error('嵌入对象缺少可编辑的本地附件绑定，未移动。');
    const drawing = openDrawing(entries, context, target.drawingPartPath);
    const pair=target.camera && target.camera.legacyShapeId!=='0'
        ? cameraPair(entries,drawing.partPath,drawing.root,target.numericId) : undefined;
    const parent=pair?.parent ?? (target.control ? formAnchorParent(drawing.root,target) : drawing.root);
    if (!parent) throw new Error('Missing XLSX drawing anchor host');
    const anchor = pair?.anchor ?? drawingAnchorById(parent, target.numericId);
    const replacement = createAnchor(drawing, edit.anchor, anchor.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && !['from', 'to', 'pos', 'ext', 'clientData'].includes(node.name.localName)));
    if (replacement.name.localName === anchor.name.localName) replacement.attributes = [...anchor.attributes];
    const client = firstOoxmlElement(anchor, anchor.name.namespaceUri, 'clientData');
    if (client) replacement.children[replacement.children.length - 1] = client;
    if(pair)moveCameraPair(entries,pair,model,edit.anchor);
    parent.children.splice(parent.children.indexOf(anchor), 1, replacement);
    writeXlsxPartTree(entries, drawing.partPath, drawing.document);
    if (target.control || target.kind==='attachment')
        moveXlsxBoundObject(entries, edit.sheetId, target, model, edit.anchor, edit.columnDigitWidth);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

export function applyXlsxGroupDrawings(entries: Map<string, Uint8Array>, edit: {sheetId:string;drawingIds:readonly string[]}) {
    const before=snapshotXlsxPartState(entries);
    const model=parseXlsxWorksheetModel(entries,edit.sheetId);
    const ids=edit.drawingIds;
    if (!isList(ids) || !ids.length || new Set(ids).size!==ids.length) throw new TypeError('请选择不同的绘图对象');
    const items=model.drawings.filter(o=>ids.includes(o.id));
    const firstItem=items[0];
    if (!firstItem || items.length!==ids.length || new Set(items.map(o=>o.drawingPartPath)).size!==1)
        throw new Error('请选择同一工作表的绘图对象');
    const drawing=openDrawing(entries,drawingContext(entries,edit.sheetId),firstItem.drawingPartPath);
    const ns=drawing.root.name.namespaceUri;
    const art=ns===strictSpreadsheetDrawing?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const prefix=ensureNamespace(drawing.root,'a',art);
    const a=(name: string,attrs: OoxmlXmlAttribute[]=[],children: OoxmlXmlNode[]=[])=>ooxmlElement(ooxmlName(prefix,name,art),attrs,children);
    const xdr=(name: string,attrs: OoxmlXmlAttribute[]=[],children: OoxmlXmlNode[]=[])=>ooxmlElement(ooxmlName(drawing.root.name.prefix,name,ns),attrs,children);
    const axes=sheetAxes({rows:model.rows.map(row=>omitUndefined({row:row.index,hidden:row.hidden,height:row.height})),columns:model.columnRanges});
    const flags=firstItem.anchorSource;
    if (items.some(item=>item.anchorSource.printsWithSheet!==flags.printsWithSheet || item.anchorSource.locksWithSheet!==flags.locksWithSheet))
        throw new Error('所选对象的打印或锁定属性不同，请先统一属性');
    const makeAnchor=({x,y,width,height}: {x:number;y:number;width:number;height:number},node: OoxmlXmlElement)=>{
        const row=axes.rows.at(y),column=axes.columns.at(x);
        const result=createAnchor(drawing,{kind:'oneCell',from:{row,column,rowOffset:y-axes.rows.offset(row),columnOffset:x-axes.columns.offset(column)},width,height},node);
        const client=requiredDrawingChild(result,ns,'clientData');
        if(!flags.printsWithSheet)client.attributes.push(unqualified('fPrintsWithSheet','0'));
        if(!flags.locksWithSheet)client.attributes.push(unqualified('fLocksWithSheet','0'));
        return result;
    };
    const extent=(name: string,w: number,h: number)=>a(name,[unqualified('cx',pixelsEmu(w)),unqualified('cy',pixelsEmu(h))]);
    const offset=(name: string,x: number,y: number)=>a(name,[unqualified('x',pixelsEmu(x)),unqualified('y',pixelsEmu(y))]);
    function box(item: XlsxWorksheetDrawing) {
        const {start,width,height}=sheetDrawingBox(axes,item.anchor);
        return {...start,width,height};
    }
    const anchors=items.map(item=>drawingAnchorById(drawing.root,item.numericId));
    const root=drawing.root.children;
    const pos=root.indexOf(itemAt(anchors, 0));
    if (ids.length===1 && firstItem.kind==='group') {
        const info=firstItem.tree?.transform;
        const parent=box(firstItem);
        const original=worksheetDrawingObject(itemAt(anchors, 0));
        if (!original) throw new Error('Missing XLSX shape group');
        if (!info?.childWidth || !info.childHeight || info.rotation || info.flipX || info.flipY) throw new Error('请先还原组合的旋转和翻转');
        const sx=parent.width/info.childWidth,sy=parent.height/info.childHeight;
        const children=childOoxmlElements(original,ns).filter(node=>!['nvGrpSpPr','grpSpPr'].includes(node.name.localName));
        if (!children.length||children.some(node=>!['sp','cxnSp','pic'].includes(node.name.localName))) throw new Error('该组合包含不支持拆分的对象');
        const result=children.map((node,i)=>{
            const t=firstItem.tree?.children?.[i]?.transform;
            if (!t?.width || !t.height || t.width<0 || t.height<0) throw new Error('组合子项缺少有效的位置尺寸');
            return makeAnchor({x:parent.x+((t.x??0)-(info.childX??0))*sx,y:parent.y+((t.y??0)-(info.childY??0))*sy,
                width:t.width*sx,height:t.height*sy},node);
        });
        root.splice(pos,1,...result);
    } else {
        if (items.length<2 || items.some(item=>!['shape','image'].includes(item.kind) || item.indirectObject || item.lockedCanvas
          || item.kind==='image' && (item.external || item.resourceDiagnostic || !item.resourcePartPath || item.tree?.storage!=='pic')))
            throw new Error('请选择至少两个形状、文本框或内嵌图片');
        const boxes=items.map(box);
        const x=Math.min(...boxes.map(b=>b.x)),y=Math.min(...boxes.map(b=>b.y));
        const width=Math.max(...boxes.map(b=>b.x+b.width))-x,height=Math.max(...boxes.map(b=>b.y+b.height))-y;
        const nodes=anchors.map((anchor,i: number)=>{
            const obj=worksheetDrawingObject(anchor);
            if (!obj) throw new Error('Missing XLSX shape');
            const style=firstOoxmlElement(obj,ns,'spPr');
            if (!style) throw new Error('组合子项缺少形状属性');
            const old=firstOoxmlElement(style,art,'xfrm');
            if (old) style.children.splice(style.children.indexOf(old),1);
            const b=itemAt(boxes, i);
            style.children.unshift(a('xfrm',old?.attributes??[],[offset('off',b.x-x,b.y-y),extent('ext',b.width,b.height)]));
            return obj;
        });
        const id=nextDrawingId(drawing.root);
        const group=xdr('grpSp',[],[
            xdr('nvGrpSpPr',[],[xdr('cNvPr',[unqualified('id',id),unqualified('name','组合 '+id)]),xdr('cNvGrpSpPr')]),
            xdr('grpSpPr',[],[a('xfrm',[],[offset('off',0,0),extent('ext',width,height),offset('chOff',0,0),extent('chExt',width,height)])]),
            ...nodes
        ]);
        for(const anchor of anchors) root.splice(root.indexOf(anchor),1);
        root.splice(pos,0,makeAnchor({x,y,width,height},group));
    }
    writeXlsxPartTree(entries,drawing.partPath,drawing.document);
    parseXlsxWorksheetModel(entries,edit.sheetId);
    return Object.freeze(diffXlsxPartState(before,entries));
}

function drawingStyleOperations(art: string,prefix: string){
    const make=(key: string,attrs: Record<string, string|number|boolean>={},children: OoxmlXmlNode[]=[])=>{
        const node=ooxmlElement(ooxmlName(prefix,key,art),Object.entries(attrs).map(([k,v])=>unqualified(k,String(v))),children);
        if(art===OOXML_NAMESPACE.strictDrawingml)convertStrictDrawingPercentages(node);
        return node;
    };
    const set=(node: OoxmlXmlElement,k: string,v: string | number | undefined)=>setOoxmlAttribute(node,ooxmlName('',k,''),v==null?undefined:String(v));
    const child=(node: OoxmlXmlElement | undefined,k: string)=>node && firstOoxmlElement(node,art,k);
    const validate=<T extends string|boolean>(value:T,options:readonly T[])=>{
        if (!options.includes(value)) throw new RangeError('无效的绘图格式值');
        return value;
    };
    const bounded=(n: number,low: number,high: number)=>{
        if (!Number.isFinite(n)||n<low||n>high) throw new RangeError('绘图参数超出范围');
        return n;
    };
    const rgb=(color: string,opacity?: number)=>{
        if (typeof color!=='string'||!/^#?[a-f\d]{6}$/iu.test(color)) throw new TypeError('请输入六位颜色值');
        return make('srgbClr',{val:color.replace('#','').toUpperCase()},opacity==null?[]:[make('alpha',{val:Math.round(bounded(opacity,0,1)*100000)})]);
    };
    const put=(owner: OoxmlXmlElement | undefined,replaced: readonly string[],node: OoxmlXmlElement | undefined,following: readonly string[]=[])=>{
    if (!owner) throw new Error('Missing XLSX drawing style host');
        const items=owner.children;
        const is=(n: OoxmlXmlNode,keys: readonly string[])=>n.kind==='element' && n.name.namespaceUri===art && keys.includes(n.name.localName);
        if (replaced.some(k=>child(owner,k))) owner.children=items.filter(n=>!is(n,replaced));
        if (!node) return;
        const index=owner.children.findIndex(n=>is(n,following));
        owner.children.splice(index<0?owner.children.length:index,0,node);
    };
    const fills=['solidFill','noFill','gradFill','blipFill','pattFill','grpFill'];
    const effectOrder=['effectLst','effectDag','scene3d','sp3d','extLst'];
    const fill=(owner: OoxmlXmlElement | undefined,color: string,opacity: number | undefined,following: string[])=>{
        const update=color==='none'?make('noFill'):make('solidFill',{},[rgb(color,opacity)]);
        put(owner,fills,update,following);
    };
    const ensure=(owner: OoxmlXmlElement | undefined,key: string,after: string[])=>{
        const old=child(owner,key);
        if (old) return old;
        const node=make(key);
        put(owner,[],node,after);
        return node;
    };
    function rotate(node: OoxmlXmlElement | undefined,value: string){
        if(value==='none'){put(node,['scene3d'],undefined);return}
        const prst=validate(value,['isometricTopUp','perspectiveRight','perspectiveLeft','obliqueTopLeft','perspectiveFront']);
        put(node,['scene3d'],make('scene3d',{},[
            make('camera',{prst}),make('lightRig',{rig:'threePt',dir:'t'})]),['sp3d','flatTx','extLst']);
    }
    function effect(owner: OoxmlXmlElement | undefined,config: Effect){
        const {kind,color='#405060',amount=6}=config;
        const radius=Math.round(bounded(amount,0,100)*9525);
        const order=['blur','fillOverlay','glow','innerShdw','outerShdw','prstShdw','reflection','softEdge'];
        const after=['scene3d','sp3d','extLst','highlight','uLnTx','uLn','uFillTx','uFill','latin','ea','cs','sym','hlinkClick','hlinkMouseOver','rtl'];
        if(kind==='clear'){put(owner,['effectLst','effectDag'],undefined);return}
        if(child(owner,'effectDag'))throw new Error('请先清除现有高级效果');
        const list=ensure(owner,'effectLst',after);
        const name=validate(kind,['outerShdw','reflection','glow','softEdge']);
        const node=kind==='outerShdw'?make(name,{dist:radius,blurRad:radius,dir:2700000,rotWithShape:0},[rgb(color,.55)]):
            kind==='reflection'?make(name,{dist:radius,blurRad:12700,dir:5400000,algn:'bl',sy:-100000,stA:54000,endA:0,endPos:65000,rotWithShape:0}):
            kind==='glow'?make(name,{rad:radius},[rgb(color,.75)]):make(name,{rad:radius});
        put(list,[name],node,order.slice(order.indexOf(name)+1));
    }
    function paint(owner: OoxmlXmlElement,v: Paint,media: ((source:ImageSource)=>ImageLink)|undefined,after: string[]){
        let node: OoxmlXmlElement;
        if(v.kind==='gradient'){
            const stop=(pos: number,c: string)=>make('gs',{pos},[rgb(c)]);
            node=make('gradFill',{},[make('gsLst',{},[stop(0,v.color),stop(100000,v.end)]),
                make('lin',{ang:Math.round(bounded(v.angle??90,0,359)*60000),scaled:1})]);
        }else if(v.kind==='pattern'){
            node=make('pattFill',{prst:validate(v.pattern,['ltDnDiag','ltUpDiag','diagCross','smGrid','pct50','wave'])},[
                make('fgClr',{},[rgb(v.color)]),make('bgClr',{},[rgb(v.end)])]);
        }else if(v.kind==='image'&&media){
            const blip=make('blip');
            const link=media(v);
            setOoxmlAttribute(blip,link.key,link.id);
            node=make('blipFill',{},[blip,v.tile?make('tile'):make('stretch',{},[make('fillRect')])]);
        }else throw new Error('不支持的文字填充');
        put(owner,fills,node,after);
    }
    function text(body: OoxmlXmlElement | undefined,t: TextStyle,media?: (source:ImageSource)=>ImageLink){
        if (!body) throw new Error('请选择含文字的形状');

        const bp=(t.valign || t.preset!==undefined || t.rotation3d!==undefined) ? requiredDrawingChild(body,art,'bodyPr') : undefined;
        if (bp && t.valign) set(bp,'anchor',validate(t.valign,['ctr','t','b']));
        if (bp && t.preset!==undefined) {
            const warp=t.preset?make('prstTxWarp',{prst:validate(t.preset,worksheetWordArt)},[make('avLst')]):undefined;
            put(bp,['prstTxWarp'],warp,['noAutofit','normAutofit','spAutoFit','scene3d','sp3d','flatTx','extLst']);
            set(bp,'fromWordArt',warp?'1':undefined);
        }
        if(t.rotation3d!==undefined)rotate(bp,t.rotation3d);
        let cursor=0;
        if(t.range){
            bounded(t.range.start,0,65535);bounded(t.range.end,t.range.start+1,65535);
            if(!Number.isInteger(t.range.start)||!Number.isInteger(t.range.end))throw new Error('请选择有效字符范围');
        }
        let touched=false;
        for (const p of childOoxmlElements(body,art,'p')) {
            if (t.align || t.indent!==undefined) {
                let pp=child(p,'pPr');
                if (!pp) p.children.unshift(pp=make('pPr'));
                if (t.align) set(pp,'algn',validate(t.align,['l','ctr','r','just','dist']));
                if (t.indent!==undefined) set(pp,'marL',Math.round(bounded(t.indent,0,200)*9525));
            }
            for (let r of childOoxmlElements(p,art)) {
                const key=r.name.localName;
                if(key==='br'){cursor++;continue}
                if(!['r','fld'].includes(key))continue;
                const literal=child(r,'t')?.children.map(n=>n.kind==='text'?n.value:'').join('')??'';
                const offset=cursor;cursor+=literal.length;
                if(key==='fld')continue;
                if(t.range){
                    const start=Math.max(0,t.range.start-offset),end=Math.min(literal.length,t.range.end-offset);
                    if(end<=start)continue;
                    if(start>0||end<literal.length){
                        const part=(value: string)=>{
                            if(!value.isWellFormed())throw new Error('不能在字符中间断开');
                            const next=cloneOoxmlNode(r);
                            requiredDrawingChild(next,art,'t').children=[{kind:'text',value}];
                            return next;
                        };
                        const middle=part(literal.slice(start,end));
                        p.children.splice(p.children.indexOf(r),1,...(start?[part(literal.slice(0,start))]:[]),
                            middle,...(end<literal.length?[part(literal.slice(end))]:[]));
                        r=middle;
                    }
                }
                touched=true;
                let rp=child(r,'rPr');
                if (!rp) r.children.unshift(rp=make('rPr'));
                const fonts=['latin','ea','cs','sym','hlinkClick','hlinkMouseOver','rtl','extLst'];
                if (t.clear) {
                    for (const k of ['b','i','u','strike','sz']) set(rp,k,undefined);
                    put(rp,[...fills,'ln','latin','ea','cs','effectLst'],undefined);
                }
                if (t.size!==undefined) set(rp,'sz',Math.round(bounded(t.size,1,4000)*100));
                if (t.font!==undefined) {
                    if (!t.font?.trim()||t.font.length>128) throw new Error('请填写字体');
                    for(const k of ['latin','ea']) set(ensure(rp,k,fonts.slice(fonts.indexOf(k)+1)),'typeface',t.font);
                }
                for(const [k,attr,yes,no] of [['bold','b','1','0'],['italic','i','1','0'],['underline','u','sng','none'],['strike','strike','sngStrike','noStrike']] as const) {
                    if (t[k]!==undefined) set(rp,attr,validate(t[k],[true,false])?yes:no);
                }
                if (t.color) fill(rp,t.color,undefined,[...effectOrder,'highlight','uLnTx','uLn','uFillTx','uFill',...fonts]);
                if(t.paint)paint(rp,t.paint,media,['effectLst','effectDag','highlight',...fonts]);
                if(t.effect)effect(rp,t.effect);
                if(t.outline===null)put(rp,['ln'],undefined);
                if (t.outline) {
                    const ln=ensure(rp,'ln',[...fills,...effectOrder,...fonts]);
                    set(ln,'w',Math.round(bounded(t.outline.width??1,.1,50)*9525));
                    fill(ln,t.outline.color,undefined,['prstDash','custDash']);
                    put(ln,['prstDash','custDash'],make('prstDash',{val:validate(t.outline.dash??'solid',['solid','dash','dot','dashDot','lgDash'])}));
                }
            }
            cursor++;
        }
        if(!touched&&t.range)throw new Error('文字选区已变化');
    }
    return {make,set,child,validate,bounded,put,fills,effectOrder,fill,ensure,rotate,effect,text,rgb};
}

// Color changes are drawing properties. The source image may be shared by
// several anchors, including objects in another sheet.
function changePictureStyle(object: OoxmlXmlElement,xdr: string,art: string,options: PictureStyle,ops: ReturnType<typeof drawingStyleOperations>){
    if(object.name.localName!=='pic'||!options||typeof options!=='object')throw new TypeError('请选择工作表图片');
    const {make,child,validate,bounded,put,rgb}=ops;
    const blip=child(firstOoxmlElement(object,xdr,'blipFill'),'blip');
    if(!blip)throw new Error('找不到原始图片');
    const pct=(n: number)=>art===OOXML_NAMESPACE.strictDrawingml?Math.round(n*100000)/1000+'%':Math.round(n*100000);
    const keys=Object.keys(options);
    if(!keys.length||keys.some(key=>!['mode','brightness','transparent'].includes(key)))throw new TypeError('无效的图片属性');
    const attribute=(node: OoxmlXmlElement,key: string)=>getOoxmlAttribute(node,'',key);
    const fraction=(value: string | undefined)=>value?.endsWith('%')?Number(value.slice(0,-1))/100:Number(value??0)/100000;
    const wash=(node: OoxmlXmlElement)=>fraction(attribute(node,'bright'))===.7&&fraction(attribute(node,'contrast'))===-.7;
    const is=<K extends string>(node: OoxmlXmlNode,kind: K): node is OoxmlXmlElement & { name: { localName: K } }=>node.kind==='element'&&node.name.namespaceUri===art&&node.name.localName===kind;
    if(options.transparent!==undefined){
        blip.children=blip.children.filter((node)=>{
            if(!is(node,'clrChange'))return true;
            const destination=child(node,'clrTo');
            const target=destination&&child(destination,'srgbClr');
            const alpha=target&&child(target,'alpha');
            return !alpha || fraction(attribute(alpha,'val'))!==0;
        });
        if(options.transparent!==null){
            const to=rgb(options.transparent);
            to.children.push(make('alpha',{val:pct(0)}));
            blip.children.unshift(make('clrChange',{useA:'1'},[
                make('clrFrom',{},[rgb(options.transparent)]),make('clrTo',{},[to])]));
        }
    }
    if(options.mode!==undefined){
        const mode=validate(options.mode,['auto','grayscale','mono','wash']);
        blip.children=blip.children.filter((node)=>!is(node,'grayscl')&&!is(node,'biLevel')&&!(is(node,'lum')&&wash(node)));
        const color=mode==='grayscale'?make('grayscl'):mode==='mono'?make('biLevel',{thresh:pct(.5)}):
            mode==='wash'?make('lum',{bright:pct(.7),contrast:pct(-.7)}):undefined;
        if(color)put(blip,[],color,['lum','extLst']);
    }
    if(options.brightness!==undefined){
        const level=bounded(options.brightness,-1,1);
        const light=blip.children.find((node)=>is(node,'lum')&&!wash(node));
        if(light?.kind==='element'){
            if(!level && !fraction(attribute(light,'contrast')))blip.children=blip.children.filter((n)=>n!==light);
            else ops.set(light,'bright',pct(level));
        }else if(level)put(blip,[],make('lum',{bright:pct(level)}),['extLst']);
    }
}

export function applyXlsxDrawingAppearance(entries: Map<string, Uint8Array>,edit: DrawingKey & {appearance:DrawingStyle}) {
    const before=snapshotXlsxPartState(entries);
    const {drawing,object,target}=objectEditingContext(entries,edit);
    const patch=edit.appearance;
    const xdr=drawing.root.name.namespaceUri;
    const art=xdr===strictSpreadsheetDrawing?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const prefix=ensureNamespace(drawing.root,'a',art);
    const properties=drawingObjectProperties(object);
    const shape=firstOoxmlElement(object,xdr,target.kind==='group'?'grpSpPr':'spPr');
    if (!patch || typeof patch!=='object' || !properties) throw new TypeError('缺少绘图对象参数');
    const ops=drawingStyleOperations(art,prefix);
    const {make,set,child,validate,bounded,put,fills,effectOrder,fill,ensure,rotate,effect,text}=ops;
    if(patch.picture!==undefined){
        if(target.kind!=='image')throw new TypeError('请选择工作表图片');
        changePictureStyle(object,xdr,art,patch.picture,ops);
    }
    if (patch.hidden!==undefined) set(properties,'hidden',validate(patch.hidden,[true,false])?'1':undefined);
    if (patch.order) {
        const anchor=drawingAnchorById(drawing.root,target.numericId);
        const all=drawing.root.children;
        const slots=all.flatMap((n,i)=>n.kind==='element'&&['absoluteAnchor','oneCellAnchor','twoCellAnchor'].includes(n.name.localName)?[i]:[]);
        const layers=slots.map(i=>itemAt(all,i));
        const pos=layers.indexOf(anchor);
        const order=validate(patch.order,['up','down','top','bottom']);
        const next=order==='top'?layers.length-1:order==='bottom'?0:Math.max(0,Math.min(layers.length-1,pos+(order==='up'?1:-1)));
        layers.splice(pos,1);
        layers.splice(next,0,anchor);
        slots.forEach((slot,index)=>{all[slot]=itemAt(layers, index)});
    }
    if (!shape && Object.keys(patch).some(k=>!['hidden','order'].includes(k))) throw new TypeError('此对象不支持该格式');
    for (const key of ['flipH','flipV'] as const) if (patch[key]!==undefined) {
        if (!shape) throw new Error('Missing XLSX shape transform');
        let xfrm=child(shape,'xfrm');
        if (!xfrm) shape.children.unshift(xfrm=make('xfrm'));
        set(xfrm,key,validate(patch[key],[true,false])?'1':undefined);
    }
    if (patch.fromShape!==undefined) {
        // Copy the local style tree so that scheme colours, transparency and
        // multiple effects survive. Geometry, transforms and content stay local.
        const sample=objectEditingContext(entries,{sheetId:edit.sheetId,drawingId:patch.fromShape});
        if(sample.target.kind!=='shape'||target.kind!=='shape'||sample.drawing.partPath!==drawing.partPath||
            sample.object.name.localName!=='sp'||object.name.localName!=='sp')throw new TypeError('请选择同一绘图中的两个形状。');
        const original=firstOoxmlElement(sample.object,xdr,'spPr');
        if(!original)throw new TypeError('没有可复制的形状格式。');
        const keys=[...fills,'ln','effectLst','effectDag','scene3d','sp3d'];
        const appearance=original.children.filter((node):node is OoxmlXmlElement=>node.kind==='element'&&node.name.namespaceUri===art&&keys.includes(node.name.localName));
        put(shape,keys,undefined);
        for(const part of appearance)put(shape,[],cloneOoxmlNode(part),['extLst']);
        const style=firstOoxmlElement(sample.object,xdr,'style');
        const existing=firstOoxmlElement(object,xdr,'style');
        if(existing)object.children.splice(object.children.indexOf(existing),1);
        if(style && shape)object.children.splice(object.children.indexOf(shape)+1,0,cloneOoxmlNode(style));
    }
    if(patch.resetBorder===true)put(shape,['ln'],undefined);
    if (patch.pictureShape!==undefined) {
        if(target.kind!=='image'||object.name.localName!=='pic'||typeof patch.pictureShape!=='string'||
            /(?:extBox|Connector|^line|^freeform$|^scribble$|^curve$)/u.test(patch.pictureShape))throw new TypeError('请选择图片裁剪形状');
        const locks=findOoxmlElements(object,art,'picLocks')[0];
        if(locks&&['1','true'].includes(getOoxmlAttribute(locks,'','noCrop')??''))throw new Error('XLSX picture crop is locked');
        put(shape,['prstGeom','custGeom'],createShapeGeometry(prefix,art,patch.pictureShape),[...fills,'ln',...effectOrder]);
    }
    if (patch.geometry) {
        if (target.kind!=='shape'||object.name.localName!=='sp'||['textBox','verticalTextBox'].includes(patch.geometry)) throw new TypeError('请选择可编辑形状');
        put(shape,['prstGeom','custGeom'],createShapeGeometry(prefix,art,patch.geometry,patch.points),[...fills,'ln',...effectOrder]);
    }
    if (patch.fill!==undefined) fill(shape,patch.fill,patch.opacity,['ln',...effectOrder]);
    if (patch.stroke || patch.strokeTheme || patch.lineWidth!==undefined || patch.dash) {
        const ln=ensure(shape,'ln',effectOrder);
        if (patch.lineWidth!==undefined) set(ln,'w',Math.round(bounded(patch.lineWidth,.1,1584)*9525));
        if(patch.strokeTheme){
            const theme=validate(patch.strokeTheme,['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6']);
            if(patch.stroke)throw new TypeError('不能同时选择主题和固定边框颜色');
            put(ln,fills,make('solidFill',{},[make('schemeClr',{val:theme})]),['prstDash','custDash','round','bevel','miter','headEnd','tailEnd','extLst']);
        }
        if (patch.stroke) fill(ln,patch.stroke,patch.lineOpacity,['prstDash','custDash','round','bevel','miter','headEnd','tailEnd','extLst']);
        if (patch.dash) put(ln,['prstDash','custDash'],make('prstDash',{val:validate(patch.dash,['solid','dash','dot','dashDot','lgDash'])}),
            ['round','bevel','miter','headEnd','tailEnd','extLst']);
    }
    if(patch.rotation3d!==undefined)rotate(shape,patch.rotation3d);
    if(patch.effect)effect(shape,patch.effect);
    if(patch.text){
        let link: ImageLink|undefined;
        text(firstOoxmlElement(object,xdr,'txBody'),patch.text,v=>{
            if(link)return link;
            const pkg=inspectXlsxPackage(entries);
            const path=storeWorksheetImage(entries,pkg.parts.workbook,v);
            const id=linkWorksheetImage(entries,drawing.partPath,path,pkg.profile);
            const ns=pkg.profile.relationshipAttributes;
            return link={key:ooxmlName(ensureNamespace(drawing.root,'r',ns),'embed',ns),id};
        });
    }
    writeXlsxPartTree(entries,drawing.partPath,drawing.document);
    parseXlsxWorksheetModel(entries,edit.sheetId);
    return Object.freeze(diffXlsxPartState(before,entries));
}

export function applyXlsxSetDrawingRotationEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & {rotation:number}) {
    if (typeof edit.rotation!=='number' || !Number.isFinite(edit.rotation) || edit.rotation<0 || edit.rotation>=360) {
        throw new RangeError('请输入 0° 至 360° 之间的对象旋转角度。');
    }
    const before = snapshotXlsxPartState(entries);
    const context = drawingContext(entries,edit.sheetId);
    const model = parseXlsxWorksheetModel(entries,edit.sheetId);
    const target = model.drawings.find(drawing=>drawing.id===edit.drawingId);
    if (!target || !['image','shape','group','chart'].includes(target.kind)) throw new Error('找不到可旋转的工作表对象。');
    const drawing = openDrawing(entries,context,target.drawingPartPath);
    const anchor = drawingAnchorById(drawing.root,target.numericId);
    const object = worksheetDrawingObject(anchor);
    const namespace = drawing.root.name.namespaceUri;
    const art = namespace===strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const chart = object?.name.localName==='graphicFrame';
    const parent = chart ? object : object && firstOoxmlElement(object,namespace,object?.name.localName==='grpSp' ? 'grpSpPr' : 'spPr');
    if (!object || !parent) throw new Error('工作表对象缺少旋转所需的原生属性。');
    let transform = childOoxmlElements(parent,chart ? namespace : art,'xfrm')[0];
    const rotation = Math.round(edit.rotation*60000)%21600000;
    if (!transform && !rotation) return [];
    if (!transform) {
        if (chart) throw new Error('工作表图表缺少原生位置变换。');
        const prefix = ensureNamespace(drawing.root,'a',art);
        transform = ooxmlElement(ooxmlName(prefix,'xfrm',art));
        parent.children.unshift(transform);
    }
    setOoxmlAttribute(transform,ooxmlName('','rot',''),rotation ? String(rotation) : undefined);
    writeXlsxPartTree(entries,drawing.partPath,drawing.document);
    parseXlsxWorksheetModel(entries,edit.sheetId);
    return diffXlsxPartState(before,entries);
}

// A detached control is supplied by the verified worksheet removal, never
// by the command. Its alternate anchor needs the original binding in order
// to be identified after detachment and before the sheet can be read again.
function detachedFormAnchor(root: OoxmlXmlElement,target: XlsxWorksheetDrawing) {
    if(!target.control)throw new Error('控件与绘图的绑定不明确。');
    const id=target.control.id,xdr=root.name.namespaceUri;
    const matches=findOoxmlElements(root,xdr,'cNvPr').filter(n=>getOoxmlAttribute(n,'','id')===id);
    if(target.kind!=='control'||target.hidden||String(target.numericId)!==id||matches.length!==1)
        throw Error('控件隐藏或绘图标识不唯一，不能安全删除。');
    const controls=new Map([[id,target.control]]);
    const choice=childOoxmlElements(root,OOXML_NAMESPACE.markupCompatibility,'AlternateContent')
        .map(owner=>controlChoice(root,owner,controls)).find(Boolean);
    const anchor=choice??drawingAnchorById(root,target.numericId);
    const shape=firstOoxmlElement(anchor,xdr,'sp');
    if(!shape || getOoxmlAttribute(shape,'','macro') || findOoxmlElements(anchor,xdr,'cNvPr').length!==1)
        throw Error('控件绘图含额外内容，不能安全删除。');
    return controlRemovalOwner(root,anchor);
}

export function applyXlsxDeleteDrawingEdit(entries: Map<string, Uint8Array>, edit: DrawingKey & {deleteAttachment?:boolean}, detachedControl?: XlsxWorksheetDrawing) {
    const before = snapshotXlsxPartState(entries);
    const context = drawingContext(entries, edit.sheetId);
    const model = detachedControl ? undefined : parseXlsxWorksheetModel(entries, edit.sheetId);
    const target = detachedControl ?? model?.drawings.find(({ id }) => id === edit.drawingId);
    if (!target || target.id!==edit.drawingId)
        throw new Error(`XLSX drawing was not found: ${edit.drawingId}`);
    const drawing = openDrawing(entries, context, target.drawingPartPath);
    const pair=target.camera && target.camera.legacyShapeId!=='0'
        ? cameraPair(entries,drawing.partPath,drawing.root,target.numericId) : undefined;
    const anchor = detachedControl ? detachedFormAnchor(drawing.root,target)
        : pair?.owner ?? drawingAnchorById(drawing.root, target.numericId);
    const sheetPart=context.sheet.partPath;
    const worksheet=readXlsxPartTree(entries,sheetPart);
    const embedded=embeddedShapes(worksheet);
    const objects=embedded.get(target.numericId)??[];
    if(embedded.size&&findOoxmlElements(anchor,drawing.root.name.namespaceUri,'cNvPr').some(node=>{
        const id=Number(getOoxmlAttribute(node,'','id'));
        return id!==target.numericId&&embedded.has(id);
    }))throw new Error('选中对象包含嵌入对象或控件，已保留。');
    if(objects.length||target.kind==='attachment'||target.kind==='control'&&!detachedControl||edit.deleteAttachment!==undefined){
        if(edit.deleteAttachment!==true||target.kind!=='attachment'||model?.protection?.sheet&&model.protection?.objects)
            throw new Error('请在删除对象中明确勾选可删除的本地附件，控件及其他嵌入对象将保留。');
        const graph=readXlsxPackageGraph(entries);
        const edges=graph.relationshipSets.flatMap(set=>set.relationships.map(rel=>({
            source:set.sourcePart,id:rel.id,type:rel.type,mode:rel.targetMode,resolved:rel.resolvedTarget,
        })));
        const record=worksheetPackageAttachment(sheetPart,worksheet,drawing.document,target,objects,edges,
            part=>ooxmlContentTypeForPart(graph.contentTypes,part));
        if(!record)throw new Error('附件引用不明确，已保留嵌入对象。');
        const {root,container,object,id,preview}=record;
        if (!container) throw new Error('Missing XLSX attachment container');
        container.children.splice(container.children.indexOf(object),1);
        if(!childOoxmlElements(container).length)root.children.splice(root.children.indexOf(container),1);
        writeXlsxPartTree(entries,sheetPart,worksheet);
        const owner={partPath:sheetPart,root};
        for(const relationshipId of new Set([id,preview])) if (relationshipId) releaseDrawingResource(entries,owner,relationshipId);
    }
    if(pair){
        if(childOoxmlElements(drawing.root).length===1 && pair.links(drawing.partPath).some(link=>link.id!==target.relationshipId))
            throw new Error('照相机还有其他绘图关系，不能安全删除。');
        removeCameraPair(entries,pair);
    }
    drawing.root.children.splice(drawing.root.children.indexOf(anchor), 1);
    releaseDrawingResource(entries,drawing,target.relationshipId);
    if (childOoxmlElements(drawing.root).length > 0)
        writeXlsxPartTree(entries, drawing.partPath, drawing.document);
    else
        removeEmptyDrawing(entries, context, drawing);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

/** Rebinds the original native chart object and its chart-part graph to a separate chart sheet. */
export function applyXlsxMoveChartToSheetEdit(entries: Map<string, Uint8Array>,edit: DrawingKey & ({targetSheetId:string;anchor?:DrawingAnchor;name?:string}|{targetSheetId?:never;name:string})) {
    const before = snapshotXlsxPartState(entries);
    const context=drawingContext(entries,edit.sheetId);
    const target=parseXlsxWorksheetModel(entries,edit.sheetId).drawings.find(item=>item.id===edit.drawingId);
    if (!target || !('chartPartPath' in target) || !target.chartPartPath) throw new Error('请选择工作表里的图表。');
    if(edit.targetSheetId){
        const destination=parseXlsxWorksheetModel(entries,edit.targetSheetId);
        if(destination.protection?.sheet||edit.targetSheetId===edit.sheetId)throw new Error('请选择其他未受保护的工作表。');
        const start=edit.anchor && 'from' in edit.anchor ? edit.anchor.from : undefined;
        if(!edit.anchor||!start||destination.drawings.some(d=>'from' in d.anchor && d.anchor.from.row===start.row&&d.anchor.from.column===start.column))
            throw new Error('目标位置已有对象，请选择其他位置。');
        applyXlsxCopyChartEdit(entries,{sourceSheetId:edit.sheetId,sheetId:edit.targetSheetId,drawingId:edit.drawingId,anchor:edit.anchor});
        applyXlsxDeleteDrawingEdit(entries,edit);
        return Object.freeze(diffXlsxPartState(before,entries));
    }
    const profile=context.inspection.profile;
    const source=openDrawing(entries,context,target.drawingPartPath);
    const owningSheets=readXlsxPackageGraph(entries).relationshipSets.filter(set=>set.relationships.some(rel=>
        rel.targetMode==='Internal' && rel.resolvedTarget===source.partPath));
    if (owningSheets.some(set=>set.sourcePart!==context.sheet.partPath)) throw new Error('此绘图部件同时供其他工作表使用，不能单独移动图表。');
    const oldAnchor=drawingAnchorById(source.root,target.numericId);
    const object=oldAnchor.children.find(node=>node.kind==='element' && !['from','to','pos','ext','clientData'].includes(node.name.localName));
    if (!object) throw new Error('找不到图表的 DrawingML 对象。');
    const destination=uniquePart(entries,path.posix.dirname(source.partPath),'drawing-chart-sheet-','.xml');
    const destinationRoot=cloneOoxmlNode(source.root);
    const anchor=createAnchor({root:destinationRoot},{kind:'absolute',x:0,y:0,width:960,height:600},cloneOoxmlNode(object));
    const originalClient=firstOoxmlElement(oldAnchor,oldAnchor.name.namespaceUri,'clientData');
    if (originalClient) anchor.children[anchor.children.length-1]=cloneOoxmlNode(originalClient);
    destinationRoot.children=[anchor];
    const relationIds=(root: OoxmlXmlElement)=>{
        const result=new Set<string>();
        visitOoxmlElements({children:[root]},element=>{
            for (const attribute of element.attributes) if (attribute.name.namespaceUri===profile.relationshipAttributes) result.add(attribute.value);
        });
        return result;
    };
    const requested=relationIds(anchor);
    const associations=relationshipsFor(entries,source.partPath).filter(item=>requested.has(item.id));
    if (!associations.some(item=>item.resolvedTarget===target.chartPartPath)) throw new Error('图表的原生部件关系不存在。');
    writeXlsxPartTree(entries, destination, {...source.document,children:[destinationRoot]});
    updateOoxmlContentTypes(entries,{overrides:{[destination]:DRAWING_CONTENT_TYPE}}, xlsxPartDrafts(entries));
    updateOoxmlRelationships(entries,destination,{upsert:associations.map(({id,type,target,targetMode})=>({id,type,target,targetMode}))}, xlsxPartDrafts(entries));
    if(typeof edit.name!=='string')throw new TypeError('A new chart sheet requires a name');
    appendXlsxStandaloneChartSheet(entries,edit.name,destination);
    qualifyStandaloneChartReferences(entries,target.chartPartPath,context);
    source.root.children.splice(source.root.children.indexOf(oldAnchor),1);
    if (childOoxmlElements(source.root).length) {
        const retained=relationIds(source.root);
        updateOoxmlRelationships(entries,source.partPath,{removeIds:[...requested].filter(id=>!retained.has(id))}, xlsxPartDrafts(entries));
        writeXlsxPartTree(entries, source.partPath, source.document);
    } else removeEmptyDrawing(entries,context,source);
    parseXlsxWorksheetModel(entries,edit.sheetId);
    return Object.freeze(diffXlsxPartState(before,entries));
}

function qualifyStandaloneChartReferences(entries: Map<string, Uint8Array>,part: string,context: Context) {
    const document=readXlsxPartTree(entries, part);
    const names=new Set(context.workbook.definedNames.filter(item=>item.scope.kind==='sheet'&&item.scope.sheetId===context.sheet.id)
        .map(item=>item.name.toLowerCase()));
    const scope="'"+context.sheet.name.replaceAll("'","''")+"'!";
    let changed=false;
    visitFormulaElements(document,element=>{
        if(element.name.localName!=='f')return;
        changed=rewriteFormulaHost(element,source=>{
            const formula=source.trim();
            if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?$/iu.test(formula) && !names.has(formula.toLowerCase())) return source;
            return source.replace(formula,()=>scope+formula);
        })||changed;
    });
    if (changed) writeXlsxPartTree(entries, part, document);
}

function drawingContext(entries: OoxmlArchiveEntries, sheetId: string, allowChartSheet=false) {
    if (!sheetId) throw new TypeError('XLSX drawing sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet || sheet.kind !== 'worksheet' && !(allowChartSheet && sheet.kind==='chartSheet')) throw new Error(`XLSX editable worksheet was not found: ${sheetId}`);
    return { inspection, workbook, sheet };
}
function ensureDrawing(entries: Map<string, Uint8Array>, context: Owner) {
    const document = readXlsxPartTree(entries, context.sheet.partPath);
    const root = requiredWorksheetRoot(document, context);
    let reference = firstOoxmlElement(root, context.inspection.profile.spreadsheetml, 'drawing');
    if (reference) {
        const relationshipId = getOoxmlAttribute(reference, context.inspection.profile.relationshipAttributes, 'id');
        const relationship = relationshipsFor(entries, context.sheet.partPath).find(({ id }) => id === relationshipId);
        if (!relationship || relationship.targetMode !== 'Internal') throw new Error('XLSX drawing relationship is invalid');
        return openDrawing(entries, context, relationship.resolvedTarget);
    }
    const partPath = uniquePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.workbook), 'drawings'), 'drawing', '.xml');
    const strict = context.inspection.profile.spreadsheetml === OOXML_NAMESPACE.strictSpreadsheetml;
    const drawingNamespace = strict ? strictSpreadsheetDrawing : OOXML_NAMESPACE.spreadsheetDrawing;
    const drawingRoot = ooxmlElement(ooxmlName('xdr', 'wsDr', drawingNamespace), [
        { name: ooxmlName('xmlns', 'xdr', OOXML_NAMESPACE.xmlns), value: drawingNamespace },
        { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml },
        { name: ooxmlName('xmlns', 'c', OOXML_NAMESPACE.xmlns), value: strict ? OOXML_NAMESPACE.strictChart : OOXML_NAMESPACE.chart },
        { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: context.inspection.profile.relationshipAttributes },
    ]);
    writeXlsxPartTree(entries, partPath, { kind: 'document', declarations: [], children: [drawingRoot] });
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: DRAWING_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    const relationshipId = allocateRelationshipId(relationshipsFor(entries, context.sheet.partPath), 'rIdDrawing');
    updateOoxmlRelationships(entries, context.sheet.partPath, { upsert: [{ id: relationshipId,
        type: `${context.inspection.profile.documentRelationships}/drawing`, target: relative(context.sheet.partPath, partPath), targetMode: 'Internal' }] }, xlsxPartDrafts(entries));
    reference = ooxmlElement(ooxmlName(root.name.prefix, 'drawing', context.inspection.profile.spreadsheetml));
    const prefix = ensureNamespace(root, 'r', context.inspection.profile.relationshipAttributes);
    setOoxmlAttribute(reference, ooxmlName(prefix, 'id', context.inspection.profile.relationshipAttributes), relationshipId);
    insertWorksheetChild(root, context.inspection.profile.spreadsheetml, reference);
    writeXlsxPartTree(entries, context.sheet.partPath, document);
    return openDrawing(entries, context, partPath);
}
function openDrawing(entries: OoxmlArchiveEntries, context: Owner, partPath: string) {
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.localName !== 'wsDr') throw new Error(`XLSX drawing root is invalid: ${partPath}`);
    return { document, root, partPath, context };
}
function appendDrawing(entries: Map<string, Uint8Array>, drawing: Drawing, anchor: DrawingAnchor, object: OoxmlXmlElement) {
    const properties = drawingObjectProperties(object) ?? findOoxmlElements(object, drawing.root.name.namespaceUri, 'cNvPr')[0];
    if (properties) {
        const namespace = drawing.root.name.namespaceUri === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
        identifyXlsxDrawing(entries, properties, namespace);
    }
    drawing.root.children.push(createAnchor(drawing, anchor, object));
    writeXlsxPartTree(entries, drawing.partPath, drawing.document);
}
function createAnchor(drawing: Pick<Drawing,'root'>, edit: DrawingAnchor, object: OoxmlXmlNode | undefined) {
if (!object) throw new Error('Missing XLSX drawing object');
    validateAnchor(edit);
    const ns = drawing.root.name.namespaceUri;
    const prefix = drawing.root.name.prefix;
    let localName: string;
    let geometry: OoxmlXmlElement[];
    if (edit.kind === 'twoCell') {
        localName = 'twoCellAnchor';
        geometry = [marker(prefix, ns, 'from', edit.from), marker(prefix, ns, 'to', edit.to)];
    } else if (edit.kind === 'oneCell') {
        localName = 'oneCellAnchor';
        geometry = [marker(prefix, ns, 'from', edit.from), extent(prefix, ns, edit.width, edit.height)];
    } else {
        localName = 'absoluteAnchor';
        geometry = [ooxmlElement(ooxmlName(prefix, 'pos', ns), [unqualified('x', pixelsEmu(edit.x)), unqualified('y', pixelsEmu(edit.y))]), extent(prefix, ns, edit.width, edit.height)];
    }
    return ooxmlElement(ooxmlName(prefix, localName, ns), [], [...geometry, object, ooxmlElement(ooxmlName(prefix, 'clientData', ns))]);
}
function marker(prefix: string, ns: string, localName: string, point: DrawingPoint) {
    const fields=Object.entries(xlsxMarkerValues(point)).map(([key,value])=>textElement(prefix,key,ns,value));
    return ooxmlElement(ooxmlName(prefix,localName,ns),[],fields);
}
function extent(prefix: string, ns: string, width: number, height: number) {
    return ooxmlElement(ooxmlName(prefix, 'ext', ns), [unqualified('cx', pixelsEmu(width)), unqualified('cy', pixelsEmu(height))]);
}
function createPicture(drawing: Drawing, id: string, edit: {name:string;alt?:string}, relationshipId: string) {
    const xdr = drawing.root.name.namespaceUri;
    const a = xdr === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const r = drawing.context.inspection.profile.relationshipAttributes;
    const prefix = drawing.root.name.prefix;
    const art = ensureNamespace(drawing.root, 'a', a);
    const relationship = ensureNamespace(drawing.root, 'r', r);
    return ooxmlElement(ooxmlName(prefix, 'pic', xdr), [], [
        ooxmlElement(ooxmlName(prefix, 'nvPicPr', xdr), [], [
            ooxmlElement(ooxmlName(prefix, 'cNvPr', xdr), [unqualified('id', id), unqualified('name', edit.name), ...(edit.alt ? [unqualified('descr', edit.alt)] : [])]),
            ooxmlElement(ooxmlName(prefix, 'cNvPicPr', xdr)),
        ]),
        ooxmlElement(ooxmlName(prefix, 'blipFill', xdr), [], [
            ooxmlElement(ooxmlName(art, 'blip', a), [{ name: ooxmlName(relationship, 'embed', r), value: relationshipId }]),
            ooxmlElement(ooxmlName(art, 'stretch', a), [], [ooxmlElement(ooxmlName(art, 'fillRect', a))]),
        ]),
        ooxmlElement(ooxmlName(prefix, 'spPr', xdr), [], [
            ooxmlElement(ooxmlName(art, 'prstGeom', a), [unqualified('prst', 'rect')], [ooxmlElement(ooxmlName(art, 'avLst', a))]),
        ]),
    ]);
}
function createGraphicFrame(drawing: Drawing, id: string, edit: {name:string}, relationshipId: string) {
    const xdr = drawing.root.name.namespaceUri;
    const { drawingml: a, relationshipAttributes: r } = drawing.context.inspection.profile;
    const c = xdr === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictChart : OOXML_NAMESPACE.chart;
    const art = ensureNamespace(drawing.root, 'a', a);
    const chart = ensureNamespace(drawing.root, 'c', c);
    const rel = ensureNamespace(drawing.root, 'r', r);
    const xdrName = (name: string) => ooxmlName(drawing.root.name.prefix, name, xdr);
    return ooxmlElement(xdrName('graphicFrame'), [], [
        ooxmlElement(xdrName('nvGraphicFramePr'), [], [
            ooxmlElement(xdrName('cNvPr'), [unqualified('id', id), unqualified('name', edit.name)]),
            ooxmlElement(xdrName('cNvGraphicFramePr')),
        ]),
        ooxmlElement(xdrName('xfrm')),
        ooxmlElement(ooxmlName(art, 'graphic', a), [], [
            ooxmlElement(ooxmlName(art, 'graphicData', a), [unqualified('uri', c)], [
                ooxmlElement(ooxmlName(chart, 'chart', c), [{ name: ooxmlName(rel, 'id', r), value: relationshipId }]),
            ]),
        ]),
    ]);
}
function chartDocument(context: Context, edit: AddChart, data: ChartSeries[], pivot: PivotChart | undefined, linkedTitle: {formula:string;values?:ChartValues} | '' | undefined) {
    const c = context.inspection.profile.conformance === 'strict' ? OOXML_NAMESPACE.strictChart : OOXML_NAMESPACE.chart;
    const a = context.inspection.profile.drawingml;
    const root = ooxmlElement(ooxmlName('c', 'chartSpace', c), [
        { name: ooxmlName('xmlns', 'c', OOXML_NAMESPACE.xmlns), value: c },
        { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: a },
        { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: context.inspection.profile.relationshipAttributes },
    ]);
    const chart = ooxmlElement(ooxmlName('c', 'chart', c));
    if (linkedTitle) chart.children.push(ooxmlElement(ooxmlName('c', 'title', c), [], [
        referenceElement(c, 'tx', 'strRef', linkedTitle.formula, linkedTitle.values),
    ]));
    else if (edit.title) chart.children.push(chartTitle(c, a, edit.title));
    if (pivot) {
        root.children.push(ooxmlElement(ooxmlName('c', 'pivotSource', c), [], [textElement('c', 'name', c, pivot.source), valueElement(c, 'fmtId', pivot.format)]));
        chart.children.push(ooxmlElement(ooxmlName('c', 'pivotFmts', c), [], [ooxmlElement(ooxmlName('c', 'pivotFmt', c), [], [valueElement(c, 'idx', 0)])]));
    }
    const plotArea = ooxmlElement(ooxmlName('c', 'plotArea', c), [], [ooxmlElement(ooxmlName('c', 'layout', c))]);
    editChartLayout(plotArea,edit.manualLayout);
    const horizontal = edit.chartType === 'horizontalBar';
    const scatter = edit.chartType === 'scatter';
    const dates = edit.chartType === 'stock' || edit.categoryAxis === 'date';
    const series = data.map(spec => chartSeries(c, spec, edit.categoriesFormula, scatter, dates, edit.showPercentLabels));
    if (edit.chartType === 'combo') plotArea.children.push(chartPlot(c, 'c', 'bar', series.slice(0, 1)), chartPlot(c, 'c', 'line', series.slice(1)));
    else plotArea.children.push(chartPlot(c, 'c', edit.chartType, series,undefined,edit));
    if (edit.chartType !== 'pie') plotArea.children.push(axis(c, scatter ? 'valAx' : dates ? 'dateAx' : 'catAx', '100001', '100002', horizontal ? 'l' : 'b'),
        axis(c, 'valAx', '100002', '100001', horizontal ? 'b' : 'l'));
    chart.children.push(plotArea);
    if (edit.legend === true) chart.children.push(ooxmlElement(ooxmlName('c', 'legend', c), [], [valueElement(c, 'legendPos', edit.showPercentLabels ? 't' : 'b')]));
    chart.children.push(valueElement(c, 'plotVisOnly', '1'), valueElement(c, 'dispBlanksAs', 'gap'));
    root.children.push(chart);
    return { kind: 'document', children: [root] };
}

function chartSeries(c: string, spec: ChartSeries, categoryFormula: string|undefined, scatter: boolean, dates: boolean, showPercentLabels?: boolean) {
    const { index, name, valuesFormula, data } = spec;
    const series = ooxmlElement(ooxmlName('c', 'ser', c), [], [valueElement(c, 'idx', index), valueElement(c, 'order', index)]);
    if (spec.names && spec.nameFormula) series.children.push(referenceElement(c,'tx','strRef',spec.nameFormula,spec.names));
    else if (name) series.children.push(ooxmlElement(ooxmlName('c', 'tx', c), [], [textElement('c', 'v', c, name)]));
    // A series label overrides plot defaults and precedes both data
    // references in CT_PieSer. Values stay linked to the workbook cells.
    if (showPercentLabels) series.children.push(ooxmlElement(ooxmlName('c', 'dLbls', c), [], [
        valueElement(c, 'dLblPos', 'outEnd'), valueElement(c, 'showLegendKey', '0'),
        valueElement(c, 'showVal', '1'), valueElement(c, 'showCatName', '0'),
        valueElement(c, 'showSerName', '0'), valueElement(c, 'showPercent', '1'),
        valueElement(c, 'showBubbleSize', '0'), valueElement(c, 'showLeaderLines', '0'),
    ]));
    if (categoryFormula) series.children.push(referenceElement(c, scatter ? 'xVal' : 'cat',
        scatter || dates ? 'numRef' : 'strRef', categoryFormula, data.categories));
    series.children.push(referenceElement(c, scatter ? 'yVal' : 'val', 'numRef', valuesFormula, data.values));
    return series;
}

function chartPlot(c: string, prefix: string, type: string, series: OoxmlXmlElement[], axisIds = ['100001', '100002'], options: ChartOptions={}) {
    const percent=(value: number)=>String(value)+(c===OOXML_NAMESPACE.strictChart?'%':'');
    const variant=type==='pie'?options.pieVariant:undefined;
    const tag=variant==='3d'?'pie3DChart':variant==='ring'?'doughnutChart':
        ['pie','bar'].includes(variant??'')?'ofPieChart':CHART_TYPES.get(type);
    const grouping=['stacked','percentStacked'].includes(options.grouping??'')?options.grouping:undefined;
    const node = (local: string, val?: string) => ooxmlElement(ooxmlName(prefix, local, c), val === undefined ? [] : [unqualified('val', val)]);
    if (!tag) throw new Error('Unsupported XLSX chart type');
    const plot = node(tag);
    if (tag === 'barChart') plot.children.push(node('barDir', type === 'horizontalBar' ? 'bar' : 'col'), node('grouping', grouping??'clustered'));
    if (tag === 'lineChart' || tag === 'areaChart') plot.children.push(node('grouping', grouping??'standard'));
    if(tag==='ofPieChart')plot.children.push(node('ofPieType',variant));
    if(type==='pie')plot.children.push(node('varyColors','1'));
    if(tag==='scatterChart')plot.children.push(node('scatterStyle',
      ['line','lineMarker','smooth','smoothMarker','marker'].includes(options.scatterStyle??'')?options.scatterStyle:'marker'));
    if(tag==='lineChart'&&typeof options.markers==='boolean'){
      for(const entry of series){
        const marker=node('marker');
        marker.children.push(node('symbol',options.markers?'circle':'none'));
        const at=entry.children.findIndex(n=>n.kind==='element'&&!['idx','order','tx','spPr'].includes(n.name.localName));
        entry.children.splice(at<0?entry.children.length:at,0,marker);
      }
    }
    if (tag === 'radarChart') plot.children.push(node('radarStyle', 'marker'));
    plot.children.push(...series);
    if (tag === 'stockChart') plot.children.push(node('hiLowLines'));
    if(tag==='barChart'&&grouping)plot.children.push(node('overlap',percent(100)));
    if(tag==='lineChart'&&typeof options.markers==='boolean')plot.children.push(node('marker',options.markers?'1':'0'));
    if(tag==='doughnutChart')plot.children.push(node('holeSize',percent(52)));
    if(tag==='ofPieChart')plot.children.push(node('splitType','pos'),node('splitPos','2'),node('secondPieSize',percent(65)));
    if (type!=='pie') plot.children.push(...axisIds.map(id => node('axId', id)));
    return plot;
}
function chartTitle(c: string, a: string, value: string, cp='c', ap='a') {
    return ooxmlElement(ooxmlName(cp, 'title', c), [], [ooxmlElement(ooxmlName(cp, 'tx', c), [], [
        ooxmlElement(ooxmlName(cp, 'rich', c), [], [ooxmlElement(ooxmlName(ap, 'bodyPr', a)), ooxmlElement(ooxmlName(ap, 'lstStyle', a)),
            ooxmlElement(ooxmlName(ap, 'p', a), [], [ooxmlElement(ooxmlName(ap, 'r', a), [], [textElement(ap, 't', a, value)])])]),
    ])]);
}
function referenceElement(c: string, name: string, kind: string, formula: string, values: readonly (number | string | undefined)[] | undefined, prefix = 'c') {
    const element = (local: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName(prefix, local, c), attributes, children);
    const children = [textElement(prefix, 'f', c, formula)];
    if (values?.length) {
        const numeric = kind === 'numRef';
        const cache = element(numeric ? 'numCache' : 'strCache', [], [
            ...(numeric ? [textElement(prefix, 'formatCode', c, 'General')] : []), element('ptCount', [unqualified('val', values.length)]),
            ...values.flatMap((value, index) => value === undefined || value==='' || numeric && typeof value !== 'number' ? []
                : [element('pt', [unqualified('idx', index)], [textElement(prefix, 'v', c, String(value))])]),
        ]);
        children.push(cache);
    }
    return element(name, [], [element(kind, [], children)]);
}

function chartData(entries: OoxmlArchiveEntries, context: Context, categories: string, values: string) {
    const valuesOf = chartReferenceReader(entries, context);
    return { categories: valuesOf(categories), values: valuesOf(values) };
}

function chartVector(read: ChartReader,formula: string|undefined){
    const data=typeof formula==='string' && !/\[[^\]]+\]/u.test(formula) && read(formula,true,true);
    if(!data)
        throw new TypeError('XLSX chart series must refer to existing worksheet cell ranges (one row or column, up to 10000 points)');
    return data;
}

function chartSeriesTitle(read: ChartReader,formula: string,name?: string){
    const data=chartVector(read,formula);
    if(name!==undefined || data.length!==1)throw new TypeError('图表系列名称需要文本或单个标题单元格。');
    return data;
}

export function xlsxChartReferenceReader(entries: OoxmlArchiveEntries, sheetId: string) {
    return chartReferenceReader(entries, drawingContext(entries, sheetId));
}

function chartReferenceReader(entries: OoxmlArchiveEntries, context: Context) {
    const models = new Map<string,XlsxWorksheetModel>();
    const strings = parseXlsxSharedStringTable(entries)?.items ?? [];
    return (formula: string, full = false, vector = false) => {
        const source = formula.trim().replace(/^=/u, '');
        const range = full ? chartSourceRange(context.workbook,context.sheet.id,source) : sheetRange(source);
        if (!range || vector && range.start.row!==range.end.row && range.start.column!==range.end.column) return;
        const sheet = range.sheet ? context.workbook.sheets.find(sheet => sheet.name.toLowerCase() === range.sheet?.toLowerCase()) : context.sheet;
        const count = (range.end.row - range.start.row + 1) * (range.end.column - range.start.column + 1);
        if (!sheet || sheet.kind !== 'worksheet' || count > 10000) return;
        let model = models.get(sheet.id);
        if (!model) {
            model = parseXlsxWorksheetModel(entries, sheet.id);
            models.set(sheet.id, model);
        }
        const width = range.end.column - range.start.column + 1;
        const result: (string | number | undefined)[] = Array<string | number | undefined>(count).fill(undefined);
        for (const cell of model.cells) {
            if (cell.row < range.start.row || cell.row > range.end.row || cell.column < range.start.column || cell.column > range.end.column) continue;
            const content = cell.content;
            if (!content) continue;
            const value = content.kind === 'sharedString' ? strings[content.index]?.text
                : content.kind === 'inlineString' ? content.value.text : 'value' in content ? content.value : undefined;
            if (typeof value === 'string' || typeof value === 'number' && Number.isFinite(value)) {
                result[(cell.row - range.start.row) * width + cell.column - range.start.column] = value;
            }
        }
        if (full || result.some(value => value !== undefined)) return result;
        return undefined;
    };
}
function axis(c: string, kind: string, id: string, cross: string, position: string, prefix = 'c') {
    const value = (local: string, val: string) => ooxmlElement(ooxmlName(prefix, local, c), [unqualified('val', val)]);
    const result = ooxmlElement(ooxmlName(prefix, kind, c), [], [value('axId', id), ooxmlElement(ooxmlName(prefix, 'scaling', c), [], [value('orientation', 'minMax')]),
        value('delete', '0'), value('axPos', position), value('crossAx', cross), value('crosses', 'autoZero')]);
    if (kind === 'dateAx') configureChartCategoryAxis(result, c, prefix, true);
    return result;
}
function removeEmptyDrawing(entries: Map<string, Uint8Array>, context: Context, drawing: Drawing) {
    const worksheetDocument = readXlsxPartTree(entries, context.sheet.partPath);
    const worksheetRoot = requiredWorksheetRoot(worksheetDocument, context);
    const reference = firstOoxmlElement(worksheetRoot, context.inspection.profile.spreadsheetml, 'drawing');
    const relationshipId = getOoxmlAttribute(reference, context.inspection.profile.relationshipAttributes, 'id');
    if (!reference || !relationshipId) throw new Error('Missing worksheet drawing relationship');
    worksheetRoot.children.splice(worksheetRoot.children.indexOf(reference), 1);
    writeXlsxPartTree(entries, context.sheet.partPath, worksheetDocument);
    updateOoxmlRelationships(entries, context.sheet.partPath, { removeIds: [relationshipId] }, xlsxPartDrafts(entries));
    entries.delete(drawing.partPath);
    entries.delete(relationshipPartPath(drawing.partPath));
    updateOoxmlContentTypes(entries, { overrides: { [drawing.partPath]: null }, cleanupOrphans: true }, xlsxPartDrafts(entries));
}
function drawingAnchorById(root: OoxmlXmlElement, id: number) {
    const anchor = childOoxmlElements(root).find((candidate) => findOoxmlElements(candidate, candidate.name.namespaceUri, 'cNvPr')
        .some((properties) => Number(getOoxmlAttribute(properties, undefined, 'id')) === id));
    if (!anchor) throw new Error(`XLSX drawing anchor was not found: ${id}`);
    if (['http://purl.oclc.org/ooxml/drawingml/lockedCanvas','http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas']
        .some(ns=>findOoxmlElements(anchor,ns,'lockedCanvas').length))
        throw new Error('锁定画布仅支持查看，不能修改。');
    return anchor;
}
function nextDrawingId(root: OoxmlXmlElement) {
    return String(Math.max(0, ...findOoxmlElements(root, root.name.namespaceUri, 'cNvPr').map((element) => Number(getOoxmlAttribute(element, undefined, 'id')) || 0)) + 1);
}
function validateAnchor(anchor: DrawingAnchor): void {
    if (!anchor || !['twoCell', 'oneCell', 'absolute'].includes(anchor.kind)) throw new TypeError('XLSX drawing anchor kind is invalid');
    if (anchor.kind === 'twoCell') { validatePoint(anchor.from); validatePoint(anchor.to); }
    if (anchor.kind === 'oneCell') { validatePoint(anchor.from); positive(anchor.width, 'width'); positive(anchor.height, 'height'); }
    if (anchor.kind === 'absolute') { nonNegative(anchor.x, 'x'); nonNegative(anchor.y, 'y'); positive(anchor.width, 'width'); positive(anchor.height, 'height'); }
}
function validatePoint(point: DrawingPoint) {
    if (!point || !Number.isSafeInteger(point.row) || point.row < 1 || point.row > 1_048_576
        || !Number.isSafeInteger(point.column) || point.column < 1 || point.column > 16_384) throw new RangeError('XLSX drawing marker is outside the worksheet');
    nonNegative(point.rowOffset ?? 0, 'rowOffset'); nonNegative(point.columnOffset ?? 0, 'columnOffset');
}
function positive(value: number, name: string) { if (!Number.isFinite(value) || value <= 0) throw new RangeError(`XLSX drawing ${name} must be positive`); }
function nonNegative(value: number, name: string) { if (!Number.isFinite(value) || value < 0) throw new RangeError(`XLSX drawing ${name} must be non-negative`); }
function validateText(value: string | undefined, name: string): asserts value is string { if (typeof value !== 'string' || value.length > 255 || /[\u0000-\u001F\u007F]/u.test(value)) throw new TypeError(`XLSX ${name} is invalid`); }
function relationshipsFor(entries: OoxmlArchiveEntries, sourcePart: string) { return readXlsxPackageGraph(entries).relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships ?? []; }
function allocateRelationshipId(relationships: readonly {id:string}[], prefix: string): string { const used = new Set(relationships.map(({ id }) => id)); let i = 1; while (used.has(`${prefix}${i}`)) i += 1; return `${prefix}${i}`; }
function uniquePart(entries: OoxmlArchiveEntries, directory: string, prefix: string, extension: string) { let i = 1; while (entries.has(path.posix.join(directory, `${prefix}${i}${extension}`))) i += 1; return path.posix.join(directory, `${prefix}${i}${extension}`); }
function relative(source: string, target: string) { return path.posix.relative(path.posix.dirname(source), target); }
function relationshipPartPath(source: string) { return path.posix.join(path.posix.dirname(source), '_rels', `${path.posix.basename(source)}.rels`); }
function requiredWorksheetRoot(document: ReturnType<typeof parseOoxmlXml>, context: Owner): OoxmlXmlElement { const root = document.children.find((node) => node.kind === 'element'); if (!root || root.name.namespaceUri !== context.inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') throw new Error(`XLSX worksheet root is invalid: ${context.sheet.partPath}`); return root; }
function insertWorksheetChild(root: OoxmlXmlElement, ns: string, element: OoxmlXmlElement): void { const order = requireWorksheetChildOrder(element.name.localName); const index = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === ns && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order); root.children.splice(index < 0 ? root.children.length : index, 0, element); }
function ensureNamespace(root: OoxmlXmlElement, preferred: string, uri: string): string { const existing = root.attributes.find(({ name, value }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.prefix === 'xmlns' && value === uri); if (existing) return existing.name.localName; let prefix = preferred; let i = 2; while (root.attributes.some(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.localName === prefix)) prefix = `${preferred}${i++}`; root.attributes.push({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: uri }); return prefix; }
function pixelsEmu(value: number) { return String(Math.round(value * EMU_PER_PIXEL)); }
function unqualified(name: string, value: string | number) { return { name: ooxmlName('', name, ''), value: String(value) }; }
function textElement(prefix: string, name: string, ns: string, value: string | number): OoxmlXmlElement { return ooxmlElement(ooxmlName(prefix, name, ns), [], [{ kind: 'text', value: String(value) }]); }
function valueElement(c: string, name: string, value: number | string) { return ooxmlElement(ooxmlName('c', name, c), [unqualified('val', value)]); }

// The chart part always contains the selected series and points in ordinary
// DrawingML. Readers without our selection extension see the same chart.
// The extension carries the original series so individual exclusions can be
// reversed without rewriting cells or filtering the entire worksheet.
const chartMaskUri='urn:mokrew:xlsx:chart-selection:1';
function chartMask(root: OoxmlXmlElement | undefined,ns: string) {
    const chart=root&&firstOoxmlElement(root,ns,'chart');
    const list=chart&&firstOoxmlElement(chart,ns,'extLst');
    if(!list)return;
    const ext=childOoxmlElements(list,ns,'ext')
        .find(n=>getOoxmlAttribute(n,'','uri')===chartMaskUri);
    return ext&&firstOoxmlElement(ext,chartMaskUri,'hidden');
}

function restoreChartSources(root: OoxmlXmlElement | undefined,area: OoxmlXmlElement,ns: string) {
    const mask=chartMask(root,ns);
    if(!mask)return;
    for(const source of childOoxmlElements(mask,chartMaskUri,'source')){
        const plot=childOoxmlElements(area,ns)[Number(getOoxmlAttribute(source,'','plot'))];
        if(!plot||plot.name.localName!==getOoxmlAttribute(source,'','kind'))continue;
        clearNativeSeriesFilter(plot);
        const original=childOoxmlElements(source,ns,'ser');
        if(!original.length||original.length>10000)continue;
        const visible=childOoxmlElements(plot,ns,'ser');
        const at=visible.length?plot.children.indexOf(itemAt(visible, 0)):Number(getOoxmlAttribute(source,'','position'));
        if(!Number.isInteger(at)||at<0||at>plot.children.length)continue;
        const keep=new Set(visible);
        plot.children=plot.children.filter(n=>n.kind!=='element'||!keep.has(n));
        plot.children.splice(at,0,...original);
    }
    mask.children=mask.children.filter(n=>n.kind!=='element'||n.name.namespaceUri!==chartMaskUri||n.name.localName!=='source');
}

function projectSelectedPoints(series: OoxmlXmlElement,ns: string,excluded: Set<number>,c15: string){
    const value=firstOoxmlElement(series,ns,'val')??firstOoxmlElement(series,ns,'yVal');
    const getRange=(element: OoxmlXmlElement | undefined)=>{
        const f=element&&findOoxmlElements(element,ns,'f')[0];
        const text=f?.children.filter(n=>n.kind==='text'||n.kind==='cdata').map(n=>n.value).join('');
        const range=text&&sheetRange(text.trim().replace(/^=/u,''));
        if(!f||!range)return;
        const {start,end}=range;
        if(start.row!==end.row&&start.column!==end.column)return;
        const count=end.row-start.row+end.column-start.column+1;
        if(count<1||count>10000)return;
        const cell=(i: number)=>'$'+sheetColumn(start.column+(start.row===end.row?i:0))+'$'+(start.row===end.row?start.row:start.row+i);
        return {f,text,count,cell,qualifier:text.slice(0,text.lastIndexOf('!')+1)};
    };
    const data=getRange(value);
    if(!data)return;
    const remaining=Array.from({length:data.count},(_,i)=>i).filter(i=>!excluded.has(i));
    if(remaining.length===data.count)return;
    if(!remaining.length)throw new Error('请保留至少一个图表类别。');
    const positions=new Map(remaining.map((i,k)=>[i,k]));
    const runs: { start: number; end: number; }[]=[];
    for(const i of remaining){
        const last=runs.at(-1);
            if(last && last.end===i-1)last.end=i;
        else runs.push({start:i,end:i});
    }
    for(const key of ['cat','val','xVal','yVal','bubbleSize']){
        const owner=firstOoxmlElement(series,ns,key);
        if(!owner)continue;
        const source=getRange(owner);
        if(!source||source.count!==data.count)continue;
        const ranges=runs.map(({start,end})=>source.qualifier+source.cell(start)+(start===end?'':':'+source.cell(end)));
        const formula=ranges.length===1?itemAt(ranges, 0):'('+ranges.join(',')+')';
        if(formula.length>8192)throw new Error('选择的图表类别过于分散，请减少不连续区段。');
        const reference=childOoxmlElements(owner,ns).find(node=>node.children.includes(source.f));
        setFullReference(reference,source.text,c15);
        source.f.children=[{kind:'text',value:formula}];
        for(const kind of ['strCache','numCache'])for(const cache of findOoxmlElements(owner,ns,kind)){
            const count=firstOoxmlElement(cache,ns,'ptCount');
            if(count)setOoxmlAttribute(count,ooxmlName('','val',''),String(remaining.length));
            for(const pt of childOoxmlElements(cache,ns,'pt')){
                const index=positions.get(Number(getOoxmlAttribute(pt,'','idx')));
                if(index===undefined)cache.children.splice(cache.children.indexOf(pt),1);
                else setOoxmlAttribute(pt,ooxmlName('','idx',''),String(index));
            }
        }
    }
    for(const point of childOoxmlElements(series,ns,'dPt')){
        const source=sourcePointIndex(point,ns);
        if(!positions.has(source)){series.children.splice(series.children.indexOf(point),1);continue}
        const idx=firstOoxmlElement(point,ns,'idx');
        if(idx){
            const ordinal=Number(getOoxmlAttribute(idx,'','val'));
            const shift=[...excluded].filter(v=>v<Math.min(ordinal,source)).length;
            setOoxmlAttribute(idx,ooxmlName('','val',''),String(Math.max(0,ordinal-shift)));
        }
    }
}

function writeChartPart(entries: Map<string, Uint8Array>,part: string,document: OoxmlXmlDocument){
    const root=document.children.find(n=>n.kind==='element');
    if (!root) throw new Error('Missing XLSX chart root');
    const ns=root.name.namespaceUri;
    const mask=chartMask(root,ns);
    if(!mask)return writeXlsxPartTree(entries,part,document);
    const indices=(k: string)=>new Set((getOoxmlAttribute(mask,'',k)||'').split(' ').filter(v=>/^\d{1,5}$/u.test(v)).map(Number));
    const hidden=indices('series'),excluded=indices('categories');
    const area=firstOoxmlElement(requiredDrawingChild(root,ns,'chart'),ns,'plotArea');
    if (!area) throw new Error('Missing XLSX chart plot area');
    const c15=ensureNamespace(root,'c15',chart2012);
    childOoxmlElements(area,ns).forEach((plot,index)=>{
        const originals=childOoxmlElements(plot,ns,'ser');
        if(!originals.length)return;
        const position=plot.children.indexOf(itemAt(originals, 0));
        const source=ooxmlElement(ooxmlName(mask.name.prefix,'source',chartMaskUri),
            [unqualified('plot',index),unqualified('kind',plot.name.localName),unqualified('position',position)],originals);
        mask.children.push(source);
        const filtered: OoxmlXmlNode[]=[];
        const replaced=new Set(originals);
        plot.children=plot.children.flatMap(n=>{
            if(n.kind!=='element'||!replaced.has(n))return [n];
            const id=Number(getOoxmlAttribute(firstOoxmlElement(n,ns,'idx'),'','val'));
            const series=structuredClone(n);
            if(excluded.size)projectSelectedPoints(series,ns,excluded,c15);
            if(hidden.has(id)){filtered.push(series);return []}
            return [series];
        });
        for(const item of filtered)appendFilteredSeries(plot,item,c15);
    });
    return writeXlsxPartTree(entries,part,document);
}
// Filters and individual point styles use the original source index, not the
// index after collapsing rows. Prefer the full reference over a filtered cache.
function chartPointCount(series: OoxmlXmlElement | undefined, ns: string) {
if(!series)return 0;
    let count=0;
    for(const vector of childOoxmlElements(series,ns).filter(item=>['cat','xVal','val','yVal'].includes(item.name.localName))){
        const formula=findOoxmlElements(vector,ns,'f')[0]?.children.map(item=>'value' in item?item.value:'').join('');
        const range=formula&&sheetRange(formula.trim().replace(/^=/u,''));
        if(range) count=Math.max(count,(range.end.row-range.start.row+1)*(range.end.column-range.start.column+1));
        else count=Math.max(count,Number(getOoxmlAttribute(findOoxmlElements(vector,ns,'ptCount')[0],'','val'))||0);
    }
    return count;
}
function editChartSelection({root,area,ns,prefix}: Omit<ChartParts,'context'>,edit: ChartSelection) {
    const series=findOoxmlElements(area,ns,'ser');
    const ids=series.map(s=>Number(getOoxmlAttribute(firstOoxmlElement(s,ns,'idx'),'','val')));
    if(!isList(edit.series)||!isList(edit.categories)||
        edit.series.some((id: number)=>!ids.includes(id))||ids.every(id=>edit.series.includes(id))||
        edit.categories.length>10000||edit.categories.some((i: number)=>!Number.isInteger(i)||i<0||i>=10000))
        throw new Error('请选择有效的系列和类别，并保留至少一个系列。');
    if(edit.kind==='sheet.setChartSelection'){
        const size=series.reduce((max,item)=>Math.max(max,chartPointCount(item,ns)),0);
        if(new Set(edit.series).size!==edit.series.length||new Set(edit.categories).size!==edit.categories.length||
            edit.categories.some((i: number)=>i>=size)||size>0&&edit.categories.length===size)
            throw new Error('请选择有效且不重复的系列和类别，并保留至少一个类别。');
    }
    if(edit.seriesOrder!==undefined){
        const order=edit.seriesOrder;
        if(!isList(order)||order.length!==ids.length||new Set(order).size!==ids.length||
            new Set(ids).size!==ids.length||order.some(id=>!Number.isInteger(id)||!ids.includes(id)))
            throw new Error('请按显示顺序指定全部系列，不能遗漏或重复。');
        if(firstOoxmlElement(root,ns,'pivotSource')||findOoxmlElements(root,ns,'legendEntry').length)
            throw new Error('包含透视源或独立图例编号的图表不支持系列换序。');
        // Keep c:idx and the series subtree together. In a combination chart,
        // moving across plots would also change the series type and axes.
        const byId=new Map(ids.map((id,i)=>[id,series[i]]));
        let cursor=0;
        const plan: { plot: OoxmlXmlElement; slots: number[]; sorted: OoxmlXmlElement[]; }[]=[];
        for(const plot of childOoxmlElements(area,ns)){
            const group=childOoxmlElements(plot,ns,'ser');
            if(!group.length)continue;
            const sorted=order.slice(cursor,cursor+group.length).map(id=>byId.get(id));
            if(!sorted.every(n=>n!==undefined)||sorted.some(n=>!group.includes(n))||group.some(n=>!firstOoxmlElement(n,ns,'order')))
                throw new Error('只能在同一组图表中调整系列顺序。');
            const slots=group.map(n=>plot.children.indexOf(n));
            plan.push({plot,slots,sorted});
            cursor+=group.length;
        }
        if(cursor!==order.length)throw new Error('无法识别该图表的系列顺序。');
        let ordinal=0;
        for(const {plot,slots,sorted} of plan)sorted.forEach((node,i)=>{
            plot.children[itemAt(slots, i)]=node;
            setOoxmlAttribute(requiredDrawingChild(node,ns,'order'),ooxmlName('','val',''),String(ordinal++));
        });
    }
    const chart=requiredDrawingChild(root,ns,'chart');
    let list=firstOoxmlElement(chart,ns,'extLst');
    if(list)list.children=list.children.filter(node=>node.kind!=='element'||getOoxmlAttribute(node,'','uri')!==chartMaskUri);
    if(!edit.series.length&&!edit.categories.length){
        if(list&&!childOoxmlElements(list).length)chart.children.splice(chart.children.indexOf(list),1);
        return;
    }
    if(!list)chart.children.push(list=ooxmlElement(ooxmlName(prefix,'extLst',ns)));
    const tag=ensureNamespace(root,'mk',chartMaskUri);
    list.children.push(ooxmlElement(ooxmlName(prefix,'ext',ns),[unqualified('uri',chartMaskUri)],[
        ooxmlElement(ooxmlName(tag,'hidden',chartMaskUri),[unqualified('series',edit.series.join(' ')),
            unqualified('categories',edit.categories.join(' '))])]));
}

function editChartTitle({ns,root,prefix}: Pick<ChartCache,'root'|'ns'|'prefix'>,title: string) {
    validateText(title,'chart title');
    const chart=requiredDrawingChild(root,ns,'chart');
    const current=firstOoxmlElement(chart,ns,'title');
    const auto=firstOoxmlElement(chart,ns,'autoTitleDeleted');
    if(!chart || typeof title!=='string')throw new Error('请填写标题。');
    if(auto) setOoxmlAttribute(auto,ooxmlName('','val',''),title?'0':'1');
    if(!title){
        if(current)chart.children.splice(chart.children.indexOf(current),1);
        if(!auto)chart.children.unshift(ooxmlElement(ooxmlName(prefix,'autoTitleDeleted',ns),[unqualified('val','1')]));
        return;
    }
    const dml=ns===OOXML_NAMESPACE.strictChart?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const a=ensureNamespace(root,'a',dml);
    const rich=chartTitle(ns,dml,title,prefix,a);
    if(!current)chart.children.unshift(rich);
    else {
        const text=firstOoxmlElement(current,ns,'tx');
        if(text)current.children.splice(current.children.indexOf(text),1,itemAt(rich.children, 0));
        else current.children.unshift(itemAt(rich.children, 0));
    }
}

function editChartSource(entries: OoxmlArchiveEntries,chart: Chart,edit: ChartSource) {
    const {area,ns,context,prefix,root}=chart;
    const plots=childOoxmlElements(area,ns).filter(n=>n.name.localName.endsWith('Chart'));
    const [plot]=plots;
    if (plots.length!==1||!plot||!['barChart','lineChart','areaChart','pieChart','radarChart'].includes(plot.name.localName)||
        firstOoxmlElement(root,ns,'pivotSource')||findOoxmlElements(root,ns,'legendEntry').length)
        throw new Error('请选择一个常规图表调整数据区域。');
    const old=childOoxmlElements(plot,ns,'ser');
    const range=typeof edit.source==='string'&&sheetRange(edit.source.trim().replace(/^=/u,''));
    if(!old.length||!range||typeof edit.rows!=='boolean')throw new Error('请指定一个矩形数据区域。');
    const {start,end}=range;
    const top=start.row+(edit.includesHeader?1:0);
    const height=end.row-top+1,width=end.column-start.column;
    const count=edit.rows?height:width;
    if(height<1||width<1||height*(width+1)>10000||count>255||edit.rows&&top===1||
        plot.name.localName==='pieChart'&&count!==1)
        throw new Error('区域需要类别和数值。最多 10000 个单元格、255 个系列，按行绘制需上方标题。');
    const owner=range.sheet?context.workbook.sheets.find(s=>s.name.toLowerCase()===range.sheet?.toLowerCase()):context.sheet;
    if(!owner||owner.kind!=='worksheet')throw new Error('请选择本工作簿中的工作表。');
    const cell=(r: number,c: number)=>'$'+sheetColumn(c)+'$'+r;
    const ref=(r: number,c: number,r2=r,c2=c)=>"'"+owner.name.replaceAll("'","''")+"'!"+cell(r,c)+(r===r2&&c===c2?'':':'+cell(r2,c2));
    const read=chartReferenceReader(entries,context);
    const cat=edit.rows?ref(top-1,start.column+1,top-1,end.column):ref(top,start.column,end.row,start.column);
    const series=Array.from({length:count},(_,i)=>{
        const source=structuredClone(old[i]??itemAt(old, 0));
        const value=edit.rows?ref(top+i,start.column+1,top+i,end.column):ref(top,start.column+1+i,end.row,start.column+1+i);
        const title=edit.rows?ref(top+i,start.column):top>1?ref(top-1,start.column+1+i):undefined;
        const keys=['idx','order','tx','cat','val','dPt'];
        const tail=source.children.filter((n):n is OoxmlXmlElement=>n.kind==='element'&&!keys.includes(n.name.localName));
        const split=tail.findIndex(n=>['shape','smooth','extLst'].includes(n.name.localName));
        source.children=[
            ...['idx','order'].map(key=>ooxmlElement(ooxmlName(prefix,key,ns),[unqualified('val',i)])),
            ...(title?[referenceElement(ns,'tx','strRef',title,read(title,true),prefix)]:[]),
            ...tail.slice(0,split<0?tail.length:split),
            referenceElement(ns,'cat','strRef',cat,read(cat,true),prefix),
            referenceElement(ns,'val','numRef',value,read(value,true),prefix),
            ...(split<0?[]:tail.slice(split)),
        ];
        return source;
    });
    const first=plot.children.indexOf(itemAt(old, 0));
    plot.children=plot.children.filter(n=>n.kind!=='element'||!old.includes(n));
    plot.children.splice(first,0,...series);
    editChartSelection(chart,{series:[],categories:[]});
}

// External uses the ordinal among plotted records for c:dPt. Keep the logical
// reference in the point extension whenever that ordinal differs. A hidden
// record goes after the visible ones, so no two records share a native index.
const sourcePointUri='urn:mokrew:xlsx:source-point:1';
function sourcePointIndex(point: OoxmlXmlElement,ns: string) {
    const source=findOoxmlElements(point,sourcePointUri,'sourcePoint')[0];
    return Number(getOoxmlAttribute(source??firstOoxmlElement(point,ns,'idx'),'','val'));
}
function chartSourcePositions(entries: OoxmlArchiveEntries,context: Context,formula: string | undefined,visibleOnly: boolean,layouts: Map<string,ReturnType<typeof sheetAxes>>) {
    const range=formula&&sheetRange(formula.trim().replace(/^=/u,''));
    if(!range)return;
    const {start,end}=range;
    if((end.row-start.row+1)*(end.column-start.column+1)>10000)return;
    const sheet=range.sheet?context.workbook.sheets.find(s=>s.name.toLowerCase()===range.sheet?.toLowerCase()):context.sheet;
    if(sheet?.kind!=='worksheet')return;
    let axes=layouts.get(sheet.id);
    if(!axes){
        const model=parseXlsxWorksheetModel(entries,sheet.id);
        axes=sheetAxes({rows:model.rows.map(row=>omitUndefined({row:row.index,hidden:row.hidden,height:row.height})),columns:model.columnRanges});
        layouts.set(sheet.id,axes);
    }
    const visible: number[]=[],hidden: number[]=[];
    let index=0;
    for(let r=start.row;r<=end.row;r++)for(let c=start.column;c<=end.column;c++){
        const plotted=!visibleOnly||axes.rows.size(r)>0&&axes.columns.size(c)>0;
        (plotted?visible:hidden).push(index++);
    }
    return {visible,hidden};
}

function projectChartPointIndices(entries: OoxmlArchiveEntries,{context,root,area,ns,prefix}: ChartParts,seriesIndex?: number,importExclusions?: Set<number>) {
    if(firstOoxmlElement(root,ns,'pivotSource'))return;
    const flag=firstOoxmlElement(requiredDrawingChild(root,ns,'chart'),ns,'plotVisOnly');
    const visibleOnly=!flag||!['0','false'].includes(getOoxmlAttribute(flag,'','val')??'');
    const layouts=new Map<string,ReturnType<typeof sheetAxes>>();
    for(const series of findOoxmlElements(area,ns,'ser')){
        if(seriesIndex!==undefined&&Number(getOoxmlAttribute(firstOoxmlElement(series,ns,'idx'),'','val'))!==seriesIndex)continue;
        const points=childOoxmlElements(series,ns,'dPt');
        if(!points.length)continue;
        const values=firstOoxmlElement(series,ns,'val')??firstOoxmlElement(series,ns,'yVal');
        const formula=values&&findOoxmlElements(values,ns,'f')[0]?.children.filter(n=>n.kind==='text'||n.kind==='cdata').map(n=>n.value).join('');
        const mapping=chartSourcePositions(entries,context,formula,visibleOnly,layouts);
        if(!mapping)continue;
        const {visible,hidden}=mapping;
        const ordinals=new Map([...visible,...hidden].map((n,i)=>[n,i]));
        const rendered=importExclusions&&visible.filter(i=>!importExclusions.has(i));
        for(const point of points){
            const idx=firstOoxmlElement(point,ns,'idx');
            if(!idx)continue;
            const old=Number(getOoxmlAttribute(idx,'','val'));
            const source=rendered&&!findOoxmlElements(point,sourcePointUri,'sourcePoint').length?
                rendered[old]??old:sourcePointIndex(point,ns);
            const ordinal=ordinals.get(source);
            if(ordinal===undefined||ordinal===old&&!(rendered&&ordinal!==source))continue;
            setOoxmlAttribute(idx,ooxmlName('','val',''),String(ordinal));
            let list=firstOoxmlElement(point,ns,'extLst');
            if(list)list.children=list.children.filter(n=>n.kind!=='element'||getOoxmlAttribute(n,'','uri')!==sourcePointUri);
            if(ordinal!==source){
                if(!list){list=ooxmlElement(ooxmlName(prefix,'extLst',ns));point.children.push(list)}
                const mk=ensureNamespace(root,'mk',sourcePointUri);
                list.children.push(ooxmlElement(ooxmlName(prefix,'ext',ns),[unqualified('uri',sourcePointUri)],[
                    ooxmlElement(ooxmlName(mk,'sourcePoint',sourcePointUri),[unqualified('val',source)])]));
            }else if(list&&!childOoxmlElements(list).length)point.children.splice(point.children.indexOf(list),1);
        }
    }
}

function editChartAppearance({root,area,ns,prefix}: Omit<ChartParts,'context'>,edit: ChartAppearance) {
    if(edit.element!==undefined&&(edit.seriesIndex!==undefined||edit.pointIndex!==undefined))
        throw new Error('请分别选择图表元素、系列或数据点。');
    const dml=ns===OOXML_NAMESPACE.strictChart?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const a=ensureNamespace(root,'a',dml);
    const index=(n: OoxmlXmlElement)=>Number(getOoxmlAttribute(firstOoxmlElement(n,ns,'idx'),'','val'));
    const match=findOoxmlElements(area,ns,'ser').filter(n=>index(n)===edit.seriesIndex);
    const graph=firstOoxmlElement(root,ns,'chart');
    const entire=edit.element==='chart'?root:edit.element==='plot'?area:
        (edit.element==='title'||edit.element==='legend')?graph&&firstOoxmlElement(graph,ns,edit.element):undefined;
    if(edit.element==='title'&&edit.text){
        const tx=entire&&firstOoxmlElement(entire,ns,'tx');
        const rich=tx&&firstOoxmlElement(tx,ns,'rich');
        if(!rich)throw new Error('请选择可编辑的图表标题');
        drawingStyleOperations(dml,a).text(rich,edit.text);
        return;
    }
    if((edit.element&&!entire)||(!entire&&match.length!==1)||(!edit.reset&&!(edit.color===undefined&&typeof edit.shadow==='boolean')&&!/^#[\da-f]{6}$/iu.test(edit.color??'')))throw new Error('请选择有效的系列和颜色。');
    let parent=entire??itemAt(match, 0);
    const insert=(target: OoxmlXmlElement,node: OoxmlXmlElement,keys: string[])=>{
        const pos=target.children.findIndex(n=>n.kind==='element'&&!keys.includes(n.name.localName));
        target.children.splice(pos<0?target.children.length:pos,0,node);
        return node;
    };
    if(edit.pointIndex!==undefined){
        if(!Number.isInteger(edit.pointIndex)||edit.pointIndex<0||edit.pointIndex>=10000||edit.pointIndex>=chartPointCount(parent,ns))throw new Error('数据点无效。');
        parent=childOoxmlElements(parent,ns,'dPt').find(n=>sourcePointIndex(n,ns)===edit.pointIndex)??
            insert(parent,ooxmlElement(ooxmlName(prefix,'dPt',ns),[],[
                ooxmlElement(ooxmlName(prefix,'idx',ns),[unqualified('val',edit.pointIndex)])]),
            ['idx','order','tx','spPr','marker','invertIfNegative','pictureOptions','explosion','dPt']);
    }
    if(edit.reset===true){
        const old=firstOoxmlElement(parent,ns,'spPr');
        if(old)parent.children.splice(parent.children.indexOf(old),1);
        return;
    }
    const before=entire?childOoxmlElements(entire,ns).filter(n=>!['spPr','txPr','extLst','externalData','printSettings','userShapes'].includes(n.name.localName))
      .map(n=>n.name.localName):edit.pointIndex===undefined?['idx','order','tx']:
        ['idx','invertIfNegative','marker','bubble3D','explosion'];
    const shape=firstOoxmlElement(parent,ns,'spPr')??insert(parent,ooxmlElement(ooxmlName(prefix,'spPr',ns)),before);
    if(typeof edit.shadow==='boolean'){
        let effects=firstOoxmlElement(shape,dml,'effectLst');
        if(!effects && edit.shadow) {
            if(firstOoxmlElement(shape,dml,'effectDag'))throw new Error('复杂效果不能直接替换。');
            effects=insert(shape,ooxmlElement(ooxmlName(a,'effectLst',dml)),
                ['xfrm','prstGeom','custGeom','solidFill','noFill','gradFill','blipFill','pattFill','grpFill','ln']);
        }
        if(effects){
            const shadow=firstOoxmlElement(effects,dml,'outerShdw');
            if(shadow&&!edit.shadow)effects.children.splice(effects.children.indexOf(shadow),1);
            if(!shadow&&edit.shadow)insert(effects,ooxmlElement(ooxmlName(a,'outerShdw',dml),
                [unqualified('blurRad','38100'),unqualified('dist','28575'),unqualified('dir','2700000')],[
                ooxmlElement(ooxmlName(a,'srgbClr',dml),[unqualified('val','000000')],[
                    ooxmlElement(ooxmlName(a,'alpha',dml),[unqualified('val',ns===OOXML_NAMESPACE.strictChart?'32%':'32000')])])]),
                ['blur','fillOverlay','glow','innerShdw']);
        }
    }
    if(edit.color===undefined)return;
    const target=edit.line?firstOoxmlElement(shape,dml,'ln')??insert(shape,ooxmlElement(ooxmlName(a,'ln',dml)),
        ['xfrm','prstGeom','custGeom','solidFill','noFill','gradFill','blipFill','pattFill','grpFill']):shape;
    target.children=target.children.filter(n=>n.kind!=='element'||!['noFill','solidFill','gradFill','blipFill','pattFill','grpFill'].includes(n.name.localName));
    insert(target,ooxmlElement(ooxmlName(a,'solidFill',dml),[],[
        ooxmlElement(ooxmlName(a,'srgbClr',dml),[unqualified('val',edit.color.slice(1).toUpperCase())])]),
        ['xfrm','prstGeom','custGeom']);
}

function editChartElements({root,area,ns,prefix,context}: ChartParts,edit: ChartElements){
    editChartLayout(area,edit.manualLayout);
    const make=(key: string,value?: number|string|boolean)=>ooxmlElement(ooxmlName(prefix,key,ns),value===undefined?[]:[unqualified('val',String(value))]);
    function put(parent: OoxmlXmlElement | undefined,key: string,node: OoxmlXmlElement | null,following: string[]){
    if (!parent) throw new Error('Missing XLSX chart element parent');
        const old=firstOoxmlElement(parent,ns,key);
        if(old)parent.children.splice(parent.children.indexOf(old),1);
        if(!node)return;
        const at=parent.children.findIndex(c=>c.kind==='element'&&following.includes(c.name.localName));
        parent.children.splice(at<0?parent.children.length:at,0,node);
    }
    const plots=childOoxmlElements(area,ns).filter(n=>n.name.localName.endsWith('Chart'));
    if(edit.remove!==undefined){
        if(!['trendline','errBars'].includes(edit.remove))throw new Error('请选择趋势线或误差线。');
        const matches=findOoxmlElements(area,ns,'ser').filter(s=>Number(getOoxmlAttribute(firstOoxmlElement(s,ns,'idx'),'','val'))===edit.seriesIndex);
        if(matches.length!==1)throw new Error('未找到唯一的图表系列。');
        const series=itemAt(matches, 0);
        series.children=series.children.filter(n=>n.kind!=='element'||n.name.namespaceUri!==ns||n.name.localName!==edit.remove);
    }
    if(typeof edit.smooth==='boolean'){
        const series=plots.filter(p=>p.name.localName==='lineChart').flatMap(p=>childOoxmlElements(p,ns,'ser'))
          .filter(s=>Number(getOoxmlAttribute(firstOoxmlElement(s,ns,'idx'),'','val'))===edit.seriesIndex);
        if(series.length!==1)throw new Error('请选择一个折线系列。');
        put(series[0],'smooth',make('smooth',Number(edit.smooth)),['extLst']);
    }
    if(typeof edit.titleOverlay==='boolean'){
        const graph=firstOoxmlElement(root,ns,'chart');
        const title=graph&&firstOoxmlElement(graph,ns,'title');
        if(!title)throw new Error('请先添加图表标题。');
        put(title,'overlay',make('overlay',Number(edit.titleOverlay)),['spPr','txPr','extLst']);
    }
    const line=plots.find(n=>n.name.localName==='lineChart');
    const allAxes=childOoxmlElements(area,ns).filter(n=>['valAx','catAx','dateAx'].includes(n.name.localName));
    // Primary axis commands must not also reveal a hidden secondary category
    // axis or overwrite the right-axis title in a combination chart.
    const left=allAxes.find(axis=>getOoxmlAttribute(firstOoxmlElement(axis,ns,'axPos'),'','val')==='l');
    const crosses=left&&getOoxmlAttribute(firstOoxmlElement(left,ns,'crossAx'),'','val');
    const pair=crosses&&allAxes.find(axis=>getOoxmlAttribute(firstOoxmlElement(axis,ns,'axId'),'','val')===crosses);
    const axes=pair?[left,pair]:allAxes;
    const side=allAxes.find(axis=>getOoxmlAttribute(firstOoxmlElement(axis,ns,'axPos'),'','val')==='r');
    const crossId=side&&getOoxmlAttribute(firstOoxmlElement(side,ns,'crossAx'),'','val');
    const second=crossId&&allAxes.find(axis=>getOoxmlAttribute(firstOoxmlElement(axis,ns,'axId'),'','val')===crossId);
    for(const [target,key] of [[side,'secondaryVertical'],[second,'secondaryHorizontal']] as const){
        if(typeof edit[key]!=='boolean'&&typeof edit[`${key}Title` as const]!=='string')continue;
        if(!target)throw new Error('请先在次坐标轴上绘制系列。');
        if(typeof edit[key]==='boolean')put(target,'delete',make('delete',edit[key]?0:1),['axPos','majorGridlines','minorGridlines','title']);
        if(typeof edit[`${key}Title` as const]==='string'){
            const caption=edit[`${key}Title` as const],dml=context.inspection.profile.drawingml;
            validateText(caption,'secondary axis title');
            put(target,'title',caption?chartTitle(ns,dml,caption,prefix,ensureNamespace(root,'a',dml)):null,
              ['numFmt','majorTickMark','minorTickMark','tickLblPos','spPr','txPr','crossAx','crosses','crossesAt','extLst']);
        }
    }
    if(edit.axisLine!==undefined){
        const axis=allAxes.find(a=>getOoxmlAttribute(firstOoxmlElement(a,ns,'axId'),'','val')===String(edit.axisId));
        const owner=edit.grid&&axis?firstOoxmlElement(axis,ns,'majorGridlines'):axis;
        if(!owner||edit.axisLine!==null&&!/^#[a-f0-9]{6}$/iu.test(edit.axisLine))throw new Error('请选择可见坐标轴或网格线及有效颜色。');
        const dml=context.inspection.profile.drawingml;
        const a=ensureNamespace(root,'a',dml);
        const shape=firstOoxmlElement(owner,ns,'spPr')??make('spPr');
        const stroke=firstOoxmlElement(shape,dml,'ln')??ooxmlElement(ooxmlName(a,'ln',dml));
        if(!owner.children.includes(shape)&&edit.axisLine!==null)
          put(owner,'spPr',shape,['txPr','crossAx','crosses','crossesAt','extLst']);
        if(edit.axisLine===null)shape.children=shape.children.filter(n=>n!==stroke);
        else{
          if(!shape.children.includes(stroke)){
            const i=shape.children.findIndex(n=>n.kind==='element'&&['effectLst','effectDag','scene3d','sp3d','extLst'].includes(n.name.localName));
            shape.children.splice(i<0?shape.children.length:i,0,stroke);
          }
          stroke.children=stroke.children.filter(n=>n.kind!=='element'||!['noFill','solidFill','gradFill','pattFill'].includes(n.name.localName));
          stroke.children.unshift(ooxmlElement(ooxmlName(a,'solidFill',dml),[],[
            ooxmlElement(ooxmlName(a,'srgbClr',dml),[unqualified('val',edit.axisLine.slice(1).toUpperCase())])]));
        }
    }
    for(const target of ['horizontal','vertical'] as const){
        if((edit[target]===true||edit[`${target}Grid` as const]===true||edit[`${target}Title` as const])&&!axes.some(axis=>
            ['b','t'].includes(getOoxmlAttribute(firstOoxmlElement(axis,ns,'axPos'),'','val')??'')===(target==='horizontal')))
            throw new Error('所选图表不含对应的坐标轴。');
    }
    const tail=['numFmt','majorTickMark','minorTickMark','tickLblPos','spPr','txPr','crossAx','crosses','crossesAt','extLst'];
    for(const axis of axes){
        const horizontal=['b','t'].includes(getOoxmlAttribute(firstOoxmlElement(axis,ns,'axPos'),'','val')??'');
        const target=horizontal?'horizontal':'vertical';
        if(typeof edit[target]==='boolean')put(axis,'delete',make('delete',edit[target]?0:1),['axPos','majorGridlines','title',...tail]);
        if(typeof edit[`${target}Grid` as const]==='boolean')put(axis,'majorGridlines',edit[`${target}Grid` as const]?make('majorGridlines'):null,['minorGridlines','title',...tail]);
        if(typeof edit[`${target}MinorGrid` as const]==='boolean')put(axis,'minorGridlines',edit[`${target}MinorGrid` as const]?make('minorGridlines'):null,['title',...tail]);
        const caption=edit[`${target}Title` as const];
        if(typeof caption==='string'){
            validateText(caption,'axis title');
            const dml=context.inspection.profile.drawingml;
            put(axis,'title',caption?chartTitle(ns,dml,caption,prefix,ensureNamespace(root,'a',dml)):null,tail);
        }
    }
    if(typeof edit.dataTable==='boolean'){
        const old=firstOoxmlElement(area,ns,'dTable');
        const table=old??make('dTable');
        if(!old)table.children=['showHorzBorder','showVertBorder','showOutline'].map(key=>make(key,1));
        if(!old||typeof edit.dataTableKeys==='boolean')put(table,'showKeys',make('showKeys',Number(edit.dataTableKeys!==false)),['spPr','txPr','extLst']);
        put(area,'dTable',edit.dataTable?table:null,['spPr','extLst']);
    }
    for(const [index,key] of (['dropLines','hiLowLines','upDownBars'] as const).entries()){
        if(typeof edit[key]!=='boolean')continue;
        if(!line||edit[key]&&index>0&&childOoxmlElements(line,ns,'ser').length<2)throw new Error('请先选择符合系列数量要求的折线图。');
        const node=make(key);
        if(key==='upDownBars'){
            const gap=edit.barGap??150;
            if(!Number.isInteger(gap)||gap<0||gap>500)throw new Error('涨跌柱线的间隙宽度应为 0 到 500 的整数。');
            const existing=firstOoxmlElement(line,ns,key);
            if(existing&&edit[key]){
                if(edit.barGap!==undefined)put(existing,'gapWidth',make('gapWidth',ns===OOXML_NAMESPACE.strictChart?gap+'%':gap),['upBars','downBars','extLst']);
                continue;
            }
            node.children=[make('gapWidth',ns===OOXML_NAMESPACE.strictChart?gap+'%':gap),make('upBars'),make('downBars')];
        }
        put(line,key,edit[key]?node:null,[...['dropLines','hiLowLines','upDownBars'].slice(index+1),'marker','smooth','axId','extLst']);
    }
    if(edit.builtInStyle!==undefined){
        const value=edit.builtInStyle;
        if(!Number.isInteger(value)||value<1||value>48)throw new Error('图表样式编号无效。');
        const choice=readChartStyleChoice(root);
        if(choice){
            if(!choice.editable || !choice.primary || !choice.backup)throw new Error('无法同步此图表的扩展样式与回退样式。');
            setOoxmlAttribute(choice.primary,ooxmlName('','val',''),String(value+100));
            setOoxmlAttribute(choice.backup,ooxmlName('','val',''),String(value));
        }else put(root,'style',make('style',value),['clrMapOvr','pivotSource','protection','chart','spPr','txPr','extLst']);
    }
}

function requiredDrawingChild(parent: OoxmlXmlElement, namespace: string, name: string) {
    const child=firstOoxmlElement(parent,namespace,name);
    if (!child) throw new Error(`Missing XLSX drawing element: ${name}`);
    return child;
}
