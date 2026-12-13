// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/spreadsheetDrawingEditor.mjs
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, cloneOoxmlNode, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { appendXlsxStandaloneChartSheet, cloneXlsxPartGraph } from './workbookEditor.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { parseXlsxSharedStringTable } from './sharedStrings.js';
import { sheetAddress, sheetAxes, sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { editChartPresentation } from './chartPresentationEditor.js';
import { drawingObjectProperties, worksheetDrawingObject } from './worksheetDrawingSource.js';
import { linkWorksheetImage, storeWorksheetImage } from './worksheetImageMedia.js';
import { createWorksheetShape } from './worksheetShapeEditor.js';
import { insertXlsxCheckbox } from './worksheetFormControls.js';
import { slicerDrawingNamespace } from './pivotLinkedParts.js';
import { createOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { cameraExtensionUri,cameraSourceRange } from './cameraDrawing.js';
import { identifyXlsxDrawing } from './objectIdentity.js';

const DRAWING_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const EMU_PER_PIXEL = 9_525;
const strictSpreadsheetDrawing = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';
const CHART_TYPES = new Map([['bar', 'barChart'], ['horizontalBar', 'barChart'], ['line', 'lineChart'],
    ['pie', 'pieChart'], ['scatter', 'scatterChart'], ['area', 'areaChart'], ['radar', 'radarChart'],
    ['stock', 'stockChart'], ['combo', 'barChart']]);

export function applyXlsxAddImageEdit(entries, edit) {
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

export function applyXlsxAddCameraEdit(entries, edit) {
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
    const properties=firstOoxmlElement(firstOoxmlElement(picture,xdr,'nvPicPr'),xdr,'cNvPicPr');
    const camera=ooxmlElement(ooxmlName(a14,'cameraTool',OOXML_NAMESPACE.drawing2010),[
        unqualified('cellRange',capture.source),unqualified('spid','0'),
    ]);
    properties.children.push(ooxmlElement(ooxmlName(prefix,'extLst',a),[],[
        ooxmlElement(ooxmlName(prefix,'ext',a),[unqualified('uri',cameraExtensionUri)],[camera]),
    ]));
    appendDrawing(entries,drawing,edit.anchor,picture);
    parseXlsxWorksheetModel(entries,edit.sheetId);
}

export function applyXlsxAddAttachmentEdit(entries, edit) {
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
    const fallback=linkWorksheetImage(entries,sheetPart,image,context.inspection.profile);
    const shapeImage=linkWorksheetImage(entries,drawing.partPath,image,context.inspection.profile);
    const relationship=allocateRelationshipId(relationshipsFor(entries,sheetPart),'rIdAttachment');
    updateOoxmlRelationships(entries,sheetPart,{upsert:[{id:relationship,type:owner+'/oleObject',target:relative(sheetPart,part),targetMode:'Internal'}]}, xlsxPartDrafts(entries));
    const xdr=drawing.root.name.namespaceUri, prefix=ensureNamespace(root,'xdr',xdr), rPrefix=ensureNamespace(root,'r',r);
    const id=nextDrawingId(drawing.root);
    const to={row:from.row+1,column:from.column+3};
    const picture=createPicture(drawing,id,{name,alt:name},shapeImage);
    appendDrawing(entries,drawing,{kind:'twoCell',from,to},picture);
    const objectAnchor=ooxmlElement(ooxmlName(root.name.prefix,'anchor',ns),[unqualified('moveWithCells',1)],
        [marker(prefix,xdr,'from',from),marker(prefix,xdr,'to',to)]);
    const settings=ooxmlElement(ooxmlName(root.name.prefix,'objectPr',ns),[
        unqualified('altText',name),unqualified('defaultSize',0),unqualified('autoPict',0),
        {name:ooxmlName(rPrefix,'id',r),value:fallback},
    ],[objectAnchor]);
    attachments.children.push(ooxmlElement(ooxmlName(root.name.prefix,'oleObject',ns),[
        unqualified('progId','Package'),unqualified('dvAspect','DVASPECT_ICON'),unqualified('autoLoad',0),
        unqualified('shapeId',id),{name:ooxmlName(rPrefix,'id',r),value:relationship},
    ],[settings]));
    writeXlsxPartTree(entries, sheetPart, worksheet);
    parseXlsxWorksheetModel(entries,edit.sheetId);
}

export function applyXlsxAddCheckboxEdit(entries, edit) {
    insertXlsxCheckbox(entries,edit,(archive,context,command,anchor,preferred)=>{
        const drawing=ensureDrawing(archive,{inspection:context.pack,sheet:context.sheet});
        const id=String(Math.max(preferred,Number(nextDrawingId(drawing.root))));
        const xdr=drawing.root.name.namespaceUri;
        const a=OOXML_NAMESPACE.drawingml;
        const ap=ensureNamespace(drawing.root,'a',a);
        const ap14=ensureNamespace(drawing.root,'a14',OOXML_NAMESPACE.drawing2010);
        const shape=createWorksheetShape({kind:'sheet.addShape',name:command.name,text:command.name,fill:'FFFFFF',stroke:'FFFFFF'},
            id,{prefix:drawing.root.name.prefix,namespace:xdr},{prefix:ap,namespace:a});
        const props=drawingObjectProperties(shape);
        const compat=ooxmlElement(ooxmlName(ap14,'compatExt',OOXML_NAMESPACE.drawing2010),[unqualified('spid','_x0000_s'+id)]);
        const extension=ooxmlElement(ooxmlName(ap,'ext',a),[unqualified('uri','{63B3BB69-23CF-44E3-9099-C40C66FF867C}')],[compat]);
        props.children.push(ooxmlElement(ooxmlName(ap,'extLst',a),[],[extension]));
        appendDrawing(archive,drawing,anchor,shape);
        return id;
    });
}

export function addNativeSlicerDrawing(entries,edit) {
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
    const choice=ooxmlElement(ooxmlName(compatibility,'Choice',mc),[unqualified('Requires',control)],[element]);
    const alternate=ooxmlElement(ooxmlName(compatibility,'AlternateContent',mc),[],[choice,
        ooxmlElement(ooxmlName(compatibility,'Fallback',mc),[],[fallback])]);
    appendDrawing(entries,drawing,edit.anchor,alternate);
}

export function applyXlsxInsertDrawingShapeEdit(entries, edit) {
    const context = drawingContext(entries, edit.sheetId);
    const drawing = ensureDrawing(entries, context);
    const xdr = drawing.root.name.namespaceUri;
    const a = xdr === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const shape = createWorksheetShape(edit,nextDrawingId(drawing.root),{ prefix:drawing.root.name.prefix, namespace:xdr },
        { prefix:ensureNamespace(drawing.root,'a',a),namespace:a });
    appendDrawing(entries,drawing,edit.anchor,shape);
    parseXlsxWorksheetModel(entries,edit.sheetId);
}

export function applyXlsxReplaceDrawingImageEdit(entries, edit) {
    const { context, target, drawing, object } = objectEditingContext(entries, edit);
    const xdr = drawing.root.name.namespaceUri;
    const fill = object.name.localName === 'pic' && firstOoxmlElement(object, xdr, 'blipFill');
    const blip = fill && childOoxmlElements(fill).find(item => item.name.localName === 'blip'
        && [OOXML_NAMESPACE.drawingml,OOXML_NAMESPACE.strictDrawingml].includes(item.name.namespaceUri));
    if (target.kind !== 'image' || !blip) throw new Error('XLSX replacement requires a selected floating picture');
    const media = storeWorksheetImage(entries, context.inspection.parts.workbook, edit);
    const relationship = linkWorksheetImage(entries, drawing.partPath, media, context.inspection.profile);
    const ns = context.inspection.profile.relationshipAttributes;
    const prefix = ensureNamespace(drawing.root, 'r', ns);
    setOoxmlAttribute(blip, ooxmlName(prefix, 'embed', ns), relationship);
    setOoxmlAttribute(blip, ooxmlName(prefix, 'link', ns), undefined);
    writeXlsxPartTree(entries, drawing.partPath, drawing.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
}

export function applyXlsxSetDrawingCropEdit(entries, edit) {
    const { target, drawing, object } = objectEditingContext(entries, edit);
    const xdr = drawing.root.name.namespaceUri;
    const a = xdr === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const fill = target.kind === 'image' && object.name.localName === 'pic' && firstOoxmlElement(object,xdr,'blipFill');
    if (!fill) throw new Error('XLSX crop requires a selected floating picture');
    const locks = findOoxmlElements(object,a,'picLocks')[0];
    if (locks && ['1','true'].includes(getOoxmlAttribute(locks,'','noCrop'))) throw new Error('XLSX picture crop is locked');
    const keys = { l:'left', t:'top', r:'right', b:'bottom' };
    const crop = edit.crop;
    if (!crop || Object.values(keys).some(side => !Number.isFinite(crop[side]) || crop[side] < -1 || crop[side] >= 1)) {
        throw new RangeError('XLSX crop fractions are outside the picture');
    }
    const values = Object.fromEntries(Object.entries(keys).map(([key,side]) => [key,Math.round(crop[side]*100_000)]));
    if (values.l + values.r >= 100_000 || values.t + values.b >= 100_000) throw new RangeError('XLSX crop must leave visible content');
    const existing = firstOoxmlElement(fill,a,'srcRect');
    if (Object.values(values).every(value => value === 0)) {
        if (existing) fill.children.splice(fill.children.indexOf(existing),1);
    } else {
        const rectangle = existing ?? ooxmlElement(ooxmlName(ensureNamespace(drawing.root,'a',a),'srcRect',a));
        for (const [side,value] of Object.entries(values)) setOoxmlAttribute(rectangle,ooxmlName('',side,''),value ? String(value) : undefined);
        if (!existing) {
            const fillMode = fill.children.findIndex(node => node.kind === 'element' && node.name.namespaceUri === a
                && ['stretch','tile'].includes(node.name.localName));
            fill.children.splice(fillMode < 0 ? fill.children.length : fillMode,0,rectangle);
        }
    }
    writeXlsxPartTree(entries,drawing.partPath,drawing.document);
    if (edit.anchor) applyXlsxSetDrawingAnchorEdit(entries,edit);
    else parseXlsxWorksheetModel(entries,edit.sheetId);
}

export function applyXlsxSetShapeTextEdit(entries, edit) {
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
    const node=(tag,children=[])=>ooxmlElement(ooxmlName(prefix,tag,dml),[],children);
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
        const previous=runs.map(run=>firstOoxmlElement(run,dml,'t')?.children.map(text=>text.value??'').join('')??'');
        if(i<paragraphs.length&&previous.join('')===line)return copy;
        if(findOoxmlElements(copy,dml,'fld').length)throw new Error('动态字段不能改写为普通文本。');
        const pieces=Array.from(line);
        const text=(runs.length?runs:[node('r')]).map((run,index)=>{
            const count=index<runs.length-1?Array.from(previous[index]).length:pieces.length;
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
    body.children=body.children.filter(n=>!paragraphs.includes(n));
    body.children.push(...next);
    writeXlsxPartTree(entries,drawing.partPath,drawing.document);
}

export function applyXlsxSetDrawingAlternativeTextEdit(entries, edit) {
    validateText(edit.alt, 'drawing alternative text');
    const { drawing, object } = objectEditingContext(entries, edit);
    const properties = drawingObjectProperties(object);
    if (!properties) throw new Error('XLSX drawing alternative text is not editable for this object');
    setOoxmlAttribute(properties, ooxmlName('', 'descr', ''), edit.alt || undefined);
    writeXlsxPartTree(entries, drawing.partPath, drawing.document);
}

function objectEditingContext(entries, edit) {
    const context = drawingContext(entries, edit.sheetId);
    const target = parseXlsxWorksheetModel(entries, edit.sheetId).drawings.find(item => item.id === edit.drawingId);
    if (!target) throw new Error(`XLSX drawing was not found: ${edit.drawingId}`);
    const drawing = openDrawing(entries, context, target.drawingPartPath);
    const anchor = drawingAnchorById(drawing.root, target.numericId);
    const object = worksheetDrawingObject(anchor);
    if (!object) throw new Error('XLSX drawing object is not editable');
    return { context, target, drawing, object };
}

export function applyXlsxAddChartEdit(entries, edit, titleReference?: string) {
    return addChart(entries, edit, undefined, titleReference);
}

export function applyXlsxCopyChartEdit(entries, edit) {
    validateAnchor(edit.anchor);
    const before = snapshotXlsxPartState(entries);
    const source = drawingContext(entries,edit.sourceSheetId);
    const destination = drawingContext(entries,edit.sheetId);
    const sourceModel = parseXlsxWorksheetModel(entries,source.sheet.id);
    const target = sourceModel.drawings.find(item=>item.id===edit.drawingId);
    if (!target?.chartPartPath) throw new Error('要复制的图表已不存在。');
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
    const destinationRelations = [...relationshipsFor(entries,drawing.partPath)];
    const sourcePart = target.chartPartPath;
    const copiedPart = uniquePart(entries,path.posix.dirname(sourcePart),'chart-copy-','.xml');
    cloneXlsxPartGraph(entries,readXlsxPackageGraph(entries),sourcePart,copiedPart,path.posix.basename(copiedPart,'.xml'));
    qualifyStandaloneChartReferences(entries,copiedPart,source);
    const replacements = new Map();
    const upsert = [];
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
            attribute.value = replacements.get(relation.id);
        }
    });
    if (!upsert.some(relation=>relation.target===relative(drawing.partPath,copiedPart)))
        throw new Error('图表对象没有与图表部件建立关联。');
    updateOoxmlRelationships(entries,drawing.partPath,{upsert},xlsxPartDrafts(entries));
    appendDrawing(entries,drawing,edit.anchor,object);
    parseXlsxWorksheetModel(entries,edit.sheetId);
    return Object.freeze(diffXlsxPartState(before,entries));
}

function addChart(entries, edit, pivot, titleReference) {
    validateText(edit.name, 'chart name');
    validateText(edit.title ?? '', 'chart title');
    if (!CHART_TYPES.has(edit.chartType))
        throw new TypeError(`XLSX chart type is unsupported: ${edit.chartType}`);
    validateAnchor(edit.anchor);
    const specs = [{ valuesFormula: edit.valuesFormula, name: edit.seriesName }, ...(edit.extraSeries ?? [])];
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
    const categories = edit.categoriesFormula ? read(edit.categoriesFormula) : undefined;
    const data = specs.map((spec, index) => ({ ...spec, index,
        data: pivot?.data ?? {categories,values:read(spec.valuesFormula)} }));
    const linkedTitle = titleReference && { formula: titleReference, values: chartReferenceReader(entries, context)(titleReference) };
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

export function applyXlsxCreatePivotChartEdit(entries, edit, workbookName) {
    const context = drawingContext(entries, edit.sheetId);
    const active = sheetAddress(edit.cell);
    const report = active && context.workbook.advancedData?.pivotTables.find(table => {
        const range = table.sourcePart === context.sheet.partPath && table.location && sheetRange(table.location.reference);
        return range && active.row >= range.start.row && active.row <= range.end.row
            && active.column >= range.start.column && active.column <= range.end.column;
    });
    if (!report || !workbookName || !report.dataFields.length || edit.chartType === 'scatter')
        throw new Error('XLSX PivotChart needs a selected worksheet PivotTable and a supported chart type');
    const range = sheetRange(report.location.reference);
    const first = range.start.row + report.location.firstDataRow;
    const dataColumn = range.start.column + report.location.firstDataColumn;
    const rowItems = report.rowAxis?.items ?? [];
    const groupRows = new Set(rowItems.flatMap((item, index) => item.kind === 'data' || item.kind === 'default'
        && !(rowItems[index + 1]?.repeat > item.repeat) ? [index] : []));
    const last = Math.min(range.end.row, first + (Array.from(groupRows).at(-1) ?? -1));
    if (!groupRows.size || dataColumn > range.end.column || last < first)
        throw new Error('XLSX PivotChart has no displayed chart series');
    const sourceFormula = (column) => "'" + context.sheet.name.replaceAll("'", "''") + "'!$" + sheetColumn(column) + '$' + first
        + ':$' + sheetColumn(column) + '$' + last;
    const categoriesFormula = sourceFormula(range.start.column);
    const valuesFormula = sourceFormula(dataColumn);
    const captured = chartData(entries, context, categoriesFormula, valuesFormula);
    let lastCategory = '';
    const categories = [], values = [];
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
    addChart(entries, { ...edit, categoriesFormula, valuesFormula, seriesName: report.dataFields[0].name }, {
        source: `[${workbookName}]${context.sheet.name}!${report.name}`, format, data: { categories, values },
    });
    appendPivotChartFormat(entries, context, report.partPath, format);
    return Object.freeze(diffXlsxPartState(before, entries));
}

function chartEditingContext(entries, edit, context = drawingContext(entries, edit.sheetId),
    drawings = parseXlsxWorksheetModel(entries, edit.sheetId).drawings) {
    const drawing = drawings.find(item => item.id === edit.drawingId && item.kind === 'chart');
    if (!drawing?.chartPartPath) throw new Error('XLSX chart was not found in the worksheet');
    const part = drawing.chartPartPath;
    const document = readXlsxPartTree(entries, part);
    const root = document.children.find(element => element.kind === 'element');
    const ns = root?.name.namespaceUri;
    if (ns !== OOXML_NAMESPACE.chart && ns !== OOXML_NAMESPACE.strictChart)
        throw new Error('XLSX chart series editing requires a classic DrawingML chart');
    const area = findOoxmlElements(root, ns, 'plotArea')[0];
    if (!area) throw new Error('XLSX chart plot area is missing');
    return { context, part, document, root, ns, area, prefix: ensureNamespace(root, 'c', ns) };
}

export function applyXlsxChartPresentationEdit(entries, edit) {
    const chart = chartEditingContext(entries, edit);
    if(edit.kind==='sheet.setChartTitle')editChartTitle(chart,edit.title);
    else if(edit.kind==='sheet.setChartSource')editChartSource(entries,chart,edit);
    else if(edit.kind==='sheet.setChartSelection')editChartSelection(chart,edit);
    else if(edit.kind==='sheet.setChartAppearance'){
        editChartAppearance(chart,edit);
        if(edit.pointIndex!==undefined&&!firstOoxmlElement(chart.root,chart.ns,'pivotSource')){
            projectChartPointIndices(entries,chart,edit.seriesIndex);
            const read=chartReferenceReader(entries,chart.context);
            if(refreshChartCaches(entries,chart,read,true))return;
        }
    }
    else editChartPresentation(chart, edit);
    if(edit.kind==='sheet.setChartDisplay')projectChartPointIndices(entries,chart);
    writeXlsxPartTree(entries, chart.part, chart.document);
}

export function applyXlsxRefreshChartCachesEdit(entries, edit) {
    const chart = chartEditingContext(entries, edit);
    const { context, root, ns } = chart;
    if (firstOoxmlElement(root, ns, 'pivotSource')) throw new Error('Refresh this chart through its PivotTable');
    if (!refreshChartCaches(entries, chart, chartReferenceReader(entries, context))) {
        throw new Error('The chart has no supported local worksheet references to refresh');
    }
}

export function applyXlsxRefreshWorksheetChartsEdit(entries, edit) {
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

export function refreshChartCaches(entries, { part, document, root, ns, prefix }, valuesOf,missingOnly=false) {
    const referenceType = new Map([['numRef','numCache'],['strRef','strCache']]);
    let refreshed = 0;
    for (const [type, cacheType] of referenceType) {
        for (const reference of findOoxmlElements(root, ns, type)) {
            const source = firstOoxmlElement(reference, ns, 'f');
            const formula = source?.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('');
            if(missingOnly&&childOoxmlElements(firstOoxmlElement(reference,ns,cacheType),ns,'pt').length)continue;
            const values = formula && valuesOf(formula, true);
            if (!values) continue;
            let cache = firstOoxmlElement(reference, ns, cacheType);
            if (!cache) {
                cache = ooxmlElement(ooxmlName(prefix, cacheType, ns));
                reference.children.splice(reference.children.indexOf(source) + 1, 0, cache);
            }
            const node = (local, attrs = [], children = []) => ooxmlElement(ooxmlName(prefix, local, ns), attrs, children);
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
    if (refreshed) {
        writeXlsxPartTree(entries, part, document);
    }
    return refreshed;
}

export function applyXlsxUpdateChartSeriesEdit(entries, edit) {
    const { context, part, document, root, ns, area, prefix } = chartEditingContext(entries, edit);
    const candidates = area ? findOoxmlElements(area, ns, 'ser').filter(series =>
        Number(getOoxmlAttribute(firstOoxmlElement(series, ns, 'idx'), '', 'val')) === edit.seriesIndex) : [];
    if (candidates.length !== 1) throw new Error('XLSX chart series identifier must be unique');
    const series = candidates[0];
    if (edit.remove !== undefined && typeof edit.remove !== 'boolean')
        throw new TypeError('XLSX chart series remove must be boolean');
    if (edit.remove === true) {
        if (edit.categoriesFormula !== undefined || edit.valuesFormula !== undefined || edit.seriesName !== undefined)
            throw new Error('XLSX cannot change and remove the same series');
        if (firstOoxmlElement(root, ns, 'pivotSource') || findOoxmlElements(root, ns, 'legendEntry').length)
            throw new Error('XLSX chart uses a pivot source or explicit legend indices');
        const plots = childOoxmlElements(area, ns).filter(node => node.name.localName.endsWith('Chart'));
        const plot = plots.find(node => node.children.includes(series));
        const all = plots.flatMap(node => childOoxmlElements(node, ns, 'ser'));
        if (!plot || all.length < 2) throw new Error('XLSX chart needs at least one remaining series');
        const order = node => Number(getOoxmlAttribute(firstOoxmlElement(node, ns, 'order'), '', 'val'));
        const orders = all.map(order);
        if (new Set(orders).size !== all.length || !orders.every(value => Number.isInteger(value) && value >= 0))
            throw new Error('XLSX chart series order must be unique');
        // Keep series IDs stable for extension references. Drop just the axes
        // unique to the removed plot and never leave a dangling crossAx.
        if (childOoxmlElements(plot, ns, 'ser').length === 1) {
            const ids = node => childOoxmlElements(node, ns, 'axId').map(id => getOoxmlAttribute(id, '', 'val'));
            const retained = new Set(plots.filter(node => node !== plot).flatMap(ids));
            const obsolete = new Set(ids(plot).filter(id => !retained.has(id)));
            const drop = new Set([plot]);
            for (const axis of childOoxmlElements(area, ns).filter(node => node.name.localName.endsWith('Ax'))) {
                if (obsolete.has(ids(axis)[0])) drop.add(axis);
                else if (childOoxmlElements(axis, ns, 'crossAx').some(id => obsolete.has(getOoxmlAttribute(id, '', 'val'))))
                    throw new Error('XLSX remaining axes still reference the removed plot');
            }
            area.children = area.children.filter(node => !drop.has(node));
        } else plot.children.splice(plot.children.indexOf(series), 1);
        all.filter(node => node !== series).sort((a, b) => order(a) - order(b)).forEach((item, index) => {
            setOoxmlAttribute(firstOoxmlElement(item, ns, 'order'), ooxmlName('', 'val', ''), String(index));
        });
        writeXlsxPartTree(entries, part, document);
        return;
    }
    const categoryKey = firstOoxmlElement(series, ns, 'xVal') ? 'xVal' : 'cat';
    const valueKey = categoryKey === 'xVal' ? 'yVal' : 'val';
    const hasRangeEdit = edit.categoriesFormula !== undefined || edit.valuesFormula !== undefined;
    if (hasRangeEdit && firstOoxmlElement(root, ns, 'pivotSource'))
        throw new Error('XLSX PivotChart sources are defined by their PivotTable');
    const replace = (old, next) => series.children.splice(series.children.indexOf(old), 1, next);
    if (hasRangeEdit) {
        const categories = firstOoxmlElement(series, ns, categoryKey);
        const values = firstOoxmlElement(series, ns, valueKey);
        if (!categories || !values) throw new Error('XLSX chart series has no editable category and value references');
        const wrapped = (source, kind) => {
            const ref = firstOoxmlElement(source, ns, kind);
            return ref && firstOoxmlElement(ref, ns, 'f');
        };
        const categoryType = categoryKey === 'xVal' || firstOoxmlElement(categories, ns, 'numRef') ? 'numRef' : 'strRef';
        const oldFormula = (element) => element?.children.filter(child => child.kind === 'text' || child.kind === 'cdata')
            .map(child => child.value).join('');
        const categoriesFormula = edit.categoriesFormula ?? oldFormula(wrapped(categories, categoryType));
        const valuesFormula = edit.valuesFormula ?? oldFormula(wrapped(values, 'numRef'));
        for (const formula of [categoriesFormula, valuesFormula]) {
            if (typeof formula !== 'string' || /\[[^\]]+\]/u.test(formula) || !sheetRange(formula.trim().replace(/^=/u, '')))
                throw new TypeError('XLSX chart series must refer to existing worksheet cell ranges');
        }
        const data = chartData(entries, context, categoriesFormula, valuesFormula);
        if (edit.categoriesFormula !== undefined) replace(categories, referenceElement(ns, categoryKey, categoryType, categoriesFormula, data.categories, prefix));
        if (edit.valuesFormula !== undefined) replace(values, referenceElement(ns, valueKey, 'numRef', valuesFormula, data.values, prefix));
    }
    if (edit.seriesName !== undefined) {
        validateText(edit.seriesName, 'chart series name');
        const old = firstOoxmlElement(series, ns, 'tx');
        const name = ooxmlElement(ooxmlName(prefix, 'tx', ns), [], [textElement(prefix, 'v', ns, edit.seriesName)]);
        if (old) replace(old, name);
        else {
            const order = firstOoxmlElement(series, ns, 'order');
            series.children.splice(series.children.indexOf(order) + 1, 0, name);
        }
    }
    writeXlsxPartTree(entries, part, document);
}

const convertiblePlots = new Set(['barChart', 'lineChart', 'areaChart', 'pieChart', 'radarChart']);
const commonSeriesChildren = new Set(['idx', 'order', 'tx', 'spPr', 'dPt', 'dLbls', 'cat', 'val', 'extLst']);

export function applyXlsxSetChartTypeEdit(entries, edit) {
    const { part, document, area, ns, prefix } = chartEditingContext(entries, edit);
    const plots = childOoxmlElements(area, ns).filter(element => element.name.localName.endsWith('Chart'));
    const next = CHART_TYPES.get(edit.chartType);
    if (plots.length !== 1 || !convertiblePlots.has(plots[0].name.localName) || !convertiblePlots.has(next) || edit.chartType === 'combo')
        throw new Error('XLSX chart type conversion needs a single compatible category chart');
    const [source] = plots;
    const series = childOoxmlElements(source, ns, 'ser');
    if (next === 'pieChart' && series.length > 1) throw new Error('XLSX pie chart needs one data series');
    const retain = new Set(commonSeriesChildren);
    if (next === 'lineChart' || next === 'radarChart') retain.add('marker');
    if (['lineChart', 'areaChart', 'barChart'].includes(next)) { retain.add('trendline'); retain.add('errBars'); }
    if (next === 'lineChart') retain.add('smooth');
    if (next === source.name.localName) for (const member of ['pictureOptions', 'invertIfNegative', 'shape', 'explosion']) retain.add(member);
    const changed = series.map(item => ({ ...item, children: item.children.filter(node => node.kind !== 'element'
        || node.name.namespaceUri !== ns || retain.has(node.name.localName)) }));
    const axes = childOoxmlElements(area, ns).filter(element => ['catAx', 'dateAx', 'valAx', 'serAx'].includes(element.name.localName));
    const ids = childOoxmlElements(source, ns, 'axId').map(item => getOoxmlAttribute(item, '', 'val'));
    const plot = chartPlot(ns, prefix, edit.chartType, changed, ids.length === 2 ? ids : undefined);
    if (next === source.name.localName) {
        const direction = firstOoxmlElement(plot, ns, 'barDir');
        const existing = firstOoxmlElement(source, ns, 'barDir');
        if (direction && existing) setOoxmlAttribute(existing, ooxmlName('', 'val', ''), getOoxmlAttribute(direction, '', 'val'));
    } else {
        area.children.splice(area.children.indexOf(source), 1, plot);
    }
    const horizontal = edit.chartType === 'horizontalBar';
    if (next === 'pieChart') area.children = area.children.filter(element => !axes.includes(element));
    else if (!axes.length) area.children.splice(area.children.indexOf(plot) + 1, 0,
        axis(ns, 'catAx', '100001', '100002', horizontal ? 'l' : 'b', prefix),
        axis(ns, 'valAx', '100002', '100001', horizontal ? 'b' : 'l', prefix));
    else for (const item of axes) {
        const position = firstOoxmlElement(item, ns, 'axPos');
        if (position) setOoxmlAttribute(position, ooxmlName('', 'val', ''), (item.name.localName === 'valAx') === horizontal ? 'b' : 'l');
    }
    writeXlsxPartTree(entries, part, document);
}

export function applyXlsxSetChartCategoryAxisEdit(entries, edit) {
    const { context, part, document, area, ns, prefix } = chartEditingContext(entries, edit);
    const useDate = edit.categoryAxis === 'date';
    if (!useDate && edit.categoryAxis !== 'category') throw new Error('XLSX chart category axis type is invalid');
    const axes = childOoxmlElements(area, ns).filter(item => ['catAx', 'dateAx'].includes(item.name.localName));
    if (axes.length !== 1) throw new Error('XLSX chart has no unique category axis');
    const [axis] = axes;
    if ((axis.name.localName === 'dateAx') === useDate) return;
    const categoryGroups = findOoxmlElements(area, ns, 'cat');
    for (const category of categoryGroups) {
        const ref = childOoxmlElements(category, ns).find(element => ['strRef', 'numRef'].includes(element.name.localName));
        const formula = ref && firstOoxmlElement(ref, ns, 'f')?.children.map(item => item.value ?? '').join('');
        if (!formula || /\[[^\]]+\]/u.test(formula)) throw new Error('XLSX date axis requires local worksheet category cell references');
        const value = chartData(entries, context, formula, formula).categories;
        const numeric = useDate ? (value ?? []).map(item => typeof item === 'number' && Number.isFinite(item) ? item : undefined) : value;
        if (useDate && !numeric?.some(item => item !== undefined)) throw new Error('XLSX date axis requires numeric worksheet dates');
        category.children = referenceElement(ns, 'cat', useDate ? 'numRef' : 'strRef', formula, numeric, prefix).children;
    }
    configureChartCategoryAxis(axis, ns, prefix, useDate);
    writeXlsxPartTree(entries, part, document);
}

export function applyXlsxSetChartTrendlineEdit(entries, edit) {
    const { part, document, area, ns, prefix } = chartEditingContext(entries, edit);
    const plotted = ['barChart', 'lineChart', 'areaChart', 'scatterChart'];
    const series = childOoxmlElements(area, ns).filter(element => plotted.includes(element.name.localName))
        .flatMap(plot => childOoxmlElements(plot, ns, 'ser')).filter(series =>
            Number(getOoxmlAttribute(firstOoxmlElement(series, ns, 'idx'), '', 'val')) === edit.seriesIndex);
    if (series.length !== 1) throw new Error('XLSX trendline requires one compatible data series');
    const node = (local, val, children = []) => ooxmlElement(ooxmlName(prefix, local, ns), val === undefined ? [] : [unqualified('val', val)], children);
    const [source] = series;
    let line = childOoxmlElements(source, ns, 'trendline').find(item => getOoxmlAttribute(firstOoxmlElement(item, ns, 'trendlineType'), '', 'val') === 'linear');
    if (!line) {
        line = node('trendline', undefined, [node('trendlineType', 'linear')]);
        const tail = new Set(['errBars', 'cat', 'val', 'xVal', 'yVal', 'smooth', 'shape', 'extLst']);
        const index = source.children.findIndex(element => element.kind === 'element' && element.name.namespaceUri === ns && tail.has(element.name.localName));
        source.children.splice(index < 0 ? source.children.length : index, 0, line);
    }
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
    writeXlsxPartTree(entries, part, document);
}

function configureChartCategoryAxis(axis, ns, prefix, useDate) {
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

function appendPivotChartFormat(entries, context, part, format) {
    const ns = context.inspection.profile.spreadsheetml;
    const document = readXlsxPartTree(entries, part);
    const root = document.children.find(element => element.kind === 'element');
    const node = (local, attributes = [], children = []) => ooxmlElement(ooxmlName(root.name.prefix, local, ns), attributes, children);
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

export function applyXlsxSetDrawingAnchorEdit(entries, edit) {
    const before = snapshotXlsxPartState(entries);
    const context = drawingContext(entries, edit.sheetId);
    const model = parseXlsxWorksheetModel(entries, edit.sheetId);
    const target = model.drawings.find(({ id }) => id === edit.drawingId);
    if (!target)
        throw new Error(`XLSX drawing was not found: ${edit.drawingId}`);
    const drawing = openDrawing(entries, context, target.drawingPartPath);
    const anchor = drawingAnchorById(drawing.root, target.numericId);
    const replacement = createAnchor(drawing, edit.anchor, anchor.children.find((node) => node.kind === 'element'
        && !['from', 'to', 'pos', 'ext', 'clientData'].includes(node.name.localName)));
    if (replacement.name.localName === anchor.name.localName) replacement.attributes = [...anchor.attributes];
    const client = firstOoxmlElement(anchor, anchor.name.namespaceUri, 'clientData');
    if (client) replacement.children[replacement.children.length - 1] = client;
    drawing.root.children.splice(drawing.root.children.indexOf(anchor), 1, replacement);
    writeXlsxPartTree(entries, drawing.partPath, drawing.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

export function applyXlsxSetDrawingRotationEdit(entries, edit) {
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
    const parent = chart ? object : firstOoxmlElement(object,namespace,object?.name.localName==='grpSp' ? 'grpSpPr' : 'spPr');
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

export function applyXlsxDeleteDrawingEdit(entries, edit) {
    const before = snapshotXlsxPartState(entries);
    const context = drawingContext(entries, edit.sheetId);
    const model = parseXlsxWorksheetModel(entries, edit.sheetId);
    const target = model.drawings.find(({ id }) => id === edit.drawingId);
    if (!target)
        throw new Error(`XLSX drawing was not found: ${edit.drawingId}`);
    const drawing = openDrawing(entries, context, target.drawingPartPath);
    const anchor = drawingAnchorById(drawing.root, target.numericId);
    drawing.root.children.splice(drawing.root.children.indexOf(anchor), 1);
    const relationshipId = target.relationshipId;
    if (relationshipId) {
        const relationship = relationshipsFor(entries, drawing.partPath).find(({ id }) => id === relationshipId);
        updateOoxmlRelationships(entries, drawing.partPath, { removeIds: [relationshipId] }, xlsxPartDrafts(entries));
        if (relationship?.targetMode === 'Internal'
            && !relationshipsFor(entries, drawing.partPath).some(({ resolvedTarget }) => resolvedTarget === relationship.resolvedTarget)) {
            entries.delete(relationship.resolvedTarget);
            updateOoxmlContentTypes(entries, { overrides: { [relationship.resolvedTarget]: null }, cleanupOrphans: true }, xlsxPartDrafts(entries));
        }
    }
    if (childOoxmlElements(drawing.root).length > 0)
        writeXlsxPartTree(entries, drawing.partPath, drawing.document);
    else
        removeEmptyDrawing(entries, context, drawing);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

/** Rebinds the original native chart object and its chart-part graph to a separate chart sheet. */
export function applyXlsxMoveChartToSheetEdit(entries,edit) {
    const before = snapshotXlsxPartState(entries);
    const context=drawingContext(entries,edit.sheetId);
    const target=parseXlsxWorksheetModel(entries,edit.sheetId).drawings.find(item=>item.id===edit.drawingId);
    if (!target?.chartPartPath) throw new Error('请选择工作表里的图表。');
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
    const relationIds=root=>{
        const result=new Set();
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

function qualifyStandaloneChartReferences(entries,part,context) {
    const document=readXlsxPartTree(entries, part);
    const names=new Set(context.workbook.definedNames.filter(item=>item.scope.sheetId===context.sheet.id)
        .map(item=>item.name.toLowerCase()));
    const scope="'"+context.sheet.name.replaceAll("'","''")+"'!";
    let changed=false;
    for (const namespace of [OOXML_NAMESPACE.chart,OOXML_NAMESPACE.strictChart,'http://schemas.microsoft.com/office/drawing/2014/chartex']) {
        for (const element of findOoxmlElements(document,namespace,'f')) {
            const formula=element.children.filter(node=>node.kind==='text'||node.kind==='cdata').map(node=>node.value).join('').trim();
            if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?$/iu.test(formula) && !names.has(formula.toLowerCase())) continue;
            element.children=[{kind:'text',value:scope+formula}];
            changed=true;
        }
    }
    if (changed) writeXlsxPartTree(entries, part, document);
}

function drawingContext(entries, sheetId) {
    if (!sheetId) throw new TypeError('XLSX drawing sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }) => id === sheetId);
    if (!sheet || sheet.kind !== 'worksheet') throw new Error(`XLSX editable worksheet was not found: ${sheetId}`);
    return { inspection, workbook, sheet };
}
function ensureDrawing(entries, context) {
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
function openDrawing(entries, context, partPath) {
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.localName !== 'wsDr') throw new Error(`XLSX drawing root is invalid: ${partPath}`);
    return { document, root, partPath, context };
}
function appendDrawing(entries, drawing, anchor, object) {
    const properties = drawingObjectProperties(object) ?? findOoxmlElements(object, drawing.root.name.namespaceUri, 'cNvPr')[0];
    if (properties) {
        const namespace = drawing.root.name.namespaceUri === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
        identifyXlsxDrawing(entries, properties, namespace);
    }
    drawing.root.children.push(createAnchor(drawing, anchor, object));
    writeXlsxPartTree(entries, drawing.partPath, drawing.document);
}
function createAnchor(drawing, edit, object) {
    validateAnchor(edit);
    const ns = drawing.root.name.namespaceUri;
    const prefix = drawing.root.name.prefix;
    let localName;
    let geometry;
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
function marker(prefix, ns, localName, point) {
    return ooxmlElement(ooxmlName(prefix, localName, ns), [], [
        textElement(prefix, 'col', ns, String(point.column - 1)), textElement(prefix, 'colOff', ns, String(pixelsEmu(point.columnOffset ?? 0))),
        textElement(prefix, 'row', ns, String(point.row - 1)), textElement(prefix, 'rowOff', ns, String(pixelsEmu(point.rowOffset ?? 0))),
    ]);
}
function extent(prefix, ns, width, height) {
    return ooxmlElement(ooxmlName(prefix, 'ext', ns), [unqualified('cx', pixelsEmu(width)), unqualified('cy', pixelsEmu(height))]);
}
function createPicture(drawing, id, edit, relationshipId) {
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
function createGraphicFrame(drawing, id, edit, relationshipId) {
    const xdr = drawing.root.name.namespaceUri;
    const { drawingml: a, relationshipAttributes: r } = drawing.context.inspection.profile;
    const c = xdr === strictSpreadsheetDrawing ? OOXML_NAMESPACE.strictChart : OOXML_NAMESPACE.chart;
    const art = ensureNamespace(drawing.root, 'a', a);
    const chart = ensureNamespace(drawing.root, 'c', c);
    const rel = ensureNamespace(drawing.root, 'r', r);
    const xdrName = name => ooxmlName(drawing.root.name.prefix, name, xdr);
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
function chartDocument(context, edit, data, pivot, linkedTitle) {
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
    const horizontal = edit.chartType === 'horizontalBar';
    const scatter = edit.chartType === 'scatter';
    const dates = edit.chartType === 'stock' || edit.categoryAxis === 'date';
    const series = data.map(spec => chartSeries(c, spec, edit.categoriesFormula, scatter, dates));
    if (edit.chartType === 'combo') plotArea.children.push(chartPlot(c, 'c', 'bar', series.slice(0, 1)), chartPlot(c, 'c', 'line', series.slice(1)));
    else plotArea.children.push(chartPlot(c, 'c', edit.chartType, series));
    if (edit.chartType !== 'pie') plotArea.children.push(axis(c, scatter ? 'valAx' : dates ? 'dateAx' : 'catAx', '100001', '100002', horizontal ? 'l' : 'b'),
        axis(c, 'valAx', '100002', '100001', horizontal ? 'b' : 'l'));
    chart.children.push(plotArea);
    if (edit.legend === true) chart.children.push(ooxmlElement(ooxmlName('c', 'legend', c), [], [valueElement(c, 'legendPos', 'b')]));
    chart.children.push(valueElement(c, 'plotVisOnly', '1'), valueElement(c, 'dispBlanksAs', 'gap'));
    root.children.push(chart);
    return { kind: 'document', children: [root] };
}

function chartSeries(c, spec, categoryFormula, scatter, dates) {
    const { index, name, valuesFormula, data } = spec;
    const series = ooxmlElement(ooxmlName('c', 'ser', c), [], [valueElement(c, 'idx', index), valueElement(c, 'order', index)]);
    if (name) series.children.push(ooxmlElement(ooxmlName('c', 'tx', c), [], [textElement('c', 'v', c, name)]));
    if (categoryFormula) series.children.push(referenceElement(c, scatter ? 'xVal' : 'cat',
        scatter || dates ? 'numRef' : 'strRef', categoryFormula, data.categories));
    series.children.push(referenceElement(c, scatter ? 'yVal' : 'val', 'numRef', valuesFormula, data.values));
    return series;
}

function chartPlot(c, prefix, type, series, axisIds = ['100001', '100002']) {
    const tag = CHART_TYPES.get(type);
    const node = (local, val) => ooxmlElement(ooxmlName(prefix, local, c), val === undefined ? [] : [unqualified('val', val)]);
    const plot = node(tag);
    if (tag === 'barChart') plot.children.push(node('barDir', type === 'horizontalBar' ? 'bar' : 'col'), node('grouping', 'clustered'));
    if (tag === 'lineChart' || tag === 'areaChart') plot.children.push(node('grouping', 'standard'));
    if (tag === 'scatterChart') plot.children.push(node('scatterStyle', 'marker'));
    if (tag === 'radarChart') plot.children.push(node('radarStyle', 'marker'));
    plot.children.push(...series);
    if (tag === 'stockChart') plot.children.push(node('hiLowLines'));
    if (tag !== 'pieChart') plot.children.push(...axisIds.map(id => node('axId', id)));
    return plot;
}
function chartTitle(c, a, value, cp='c', ap='a') {
    return ooxmlElement(ooxmlName(cp, 'title', c), [], [ooxmlElement(ooxmlName(cp, 'tx', c), [], [
        ooxmlElement(ooxmlName(cp, 'rich', c), [], [ooxmlElement(ooxmlName(ap, 'bodyPr', a)), ooxmlElement(ooxmlName(ap, 'lstStyle', a)),
            ooxmlElement(ooxmlName(ap, 'p', a), [], [ooxmlElement(ooxmlName(ap, 'r', a), [], [textElement(ap, 't', a, value)])])]),
    ])]);
}
function referenceElement(c, name, kind, formula, values, prefix = 'c') {
    const element = (local, attributes = [], children = []) => ooxmlElement(ooxmlName(prefix, local, c), attributes, children);
    const children = [textElement(prefix, 'f', c, formula)];
    if (values?.length) {
        const numeric = kind === 'numRef';
        const cache = element(numeric ? 'numCache' : 'strCache', [], [
            ...(numeric ? [textElement(prefix, 'formatCode', c, 'General')] : []), element('ptCount', [unqualified('val', values.length)]),
            ...values.flatMap((value, index) => value === undefined || numeric && typeof value !== 'number' ? []
                : [element('pt', [unqualified('idx', index)], [textElement(prefix, 'v', c, String(value))])]),
        ]);
        children.push(cache);
    }
    return element(name, [], [element(kind, [], children)]);
}

function chartData(entries, context, categories, values) {
    const valuesOf = chartReferenceReader(entries, context);
    return { categories: valuesOf(categories), values: valuesOf(values) };
}

export function xlsxChartReferenceReader(entries, sheetId) {
    return chartReferenceReader(entries, drawingContext(entries, sheetId));
}

function chartReferenceReader(entries, context) {
    const models = new Map();
    const strings = parseXlsxSharedStringTable(entries)?.items ?? [];
    return (formula, full = false) => {
        const source = formula.trim().replace(/^=/u, '');
        let range = sheetRange(source);
        if (!range && full) {
            const name = source.toLowerCase();
            const match = context.workbook.definedNames.find(item => item.scope.sheetId === context.sheet.id && item.name.toLowerCase() === name)
                ?? context.workbook.definedNames.find(item => item.scope.kind === 'workbook' && item.name.toLowerCase() === name);
            range = match && sheetRange(match.formula.trim().replace(/^=/u, ''));
        }
        if (!range) return;
        const sheet = range.sheet ? context.workbook.sheets.find(sheet => sheet.name.toLowerCase() === range.sheet.toLowerCase()) : context.sheet;
        const count = (range.end.row - range.start.row + 1) * (range.end.column - range.start.column + 1);
        if (!sheet || sheet.kind !== 'worksheet' || count > 10000) return;
        let model = models.get(sheet.id);
        if (!model) {
            model = parseXlsxWorksheetModel(entries, sheet.id);
            models.set(sheet.id, model);
        }
        const width = range.end.column - range.start.column + 1;
        const result = Array(count).fill(undefined);
        for (const cell of model.cells) {
            if (cell.row < range.start.row || cell.row > range.end.row || cell.column < range.start.column || cell.column > range.end.column) continue;
            const content = cell.content;
            if (!content) continue;
            const value = content.kind === 'sharedString' ? strings[content.index]?.text
                : content.kind === 'inlineString' || content.kind === 'formulaString' ? content.value?.text ?? content.value : content.value;
            if (typeof value === 'string' || typeof value === 'number' && Number.isFinite(value)) {
                result[(cell.row - range.start.row) * width + cell.column - range.start.column] = value;
            }
        }
        if (full || result.some(value => value !== undefined)) return result;
    };
}
function axis(c, kind, id, cross, position, prefix = 'c') {
    const value = (local, val) => ooxmlElement(ooxmlName(prefix, local, c), [unqualified('val', val)]);
    const result = ooxmlElement(ooxmlName(prefix, kind, c), [], [value('axId', id), ooxmlElement(ooxmlName(prefix, 'scaling', c), [], [value('orientation', 'minMax')]),
        value('delete', '0'), value('axPos', position), value('crossAx', cross), value('crosses', 'autoZero')]);
    if (kind === 'dateAx') configureChartCategoryAxis(result, c, prefix, true);
    return result;
}
function removeEmptyDrawing(entries, context, drawing) {
    const worksheetDocument = readXlsxPartTree(entries, context.sheet.partPath);
    const worksheetRoot = requiredWorksheetRoot(worksheetDocument, context);
    const reference = firstOoxmlElement(worksheetRoot, context.inspection.profile.spreadsheetml, 'drawing');
    const relationshipId = getOoxmlAttribute(reference, context.inspection.profile.relationshipAttributes, 'id');
    worksheetRoot.children.splice(worksheetRoot.children.indexOf(reference), 1);
    writeXlsxPartTree(entries, context.sheet.partPath, worksheetDocument);
    updateOoxmlRelationships(entries, context.sheet.partPath, { removeIds: [relationshipId] }, xlsxPartDrafts(entries));
    entries.delete(drawing.partPath);
    entries.delete(relationshipPartPath(drawing.partPath));
    updateOoxmlContentTypes(entries, { overrides: { [drawing.partPath]: null }, cleanupOrphans: true }, xlsxPartDrafts(entries));
}
function drawingAnchorById(root, id) {
    const anchor = childOoxmlElements(root).find((candidate) => findOoxmlElements(candidate, candidate.name.namespaceUri, 'cNvPr')
        .some((properties) => Number(getOoxmlAttribute(properties, undefined, 'id')) === id));
    if (!anchor) throw new Error(`XLSX drawing anchor was not found: ${id}`);
    return anchor;
}
function nextDrawingId(root) {
    return String(Math.max(0, ...findOoxmlElements(root, root.name.namespaceUri, 'cNvPr').map((element) => Number(getOoxmlAttribute(element, undefined, 'id')) || 0)) + 1);
}
function validateAnchor(anchor) {
    if (!anchor || !['twoCell', 'oneCell', 'absolute'].includes(anchor.kind)) throw new TypeError('XLSX drawing anchor kind is invalid');
    if (anchor.kind === 'twoCell') { validatePoint(anchor.from); validatePoint(anchor.to); }
    if (anchor.kind === 'oneCell') { validatePoint(anchor.from); positive(anchor.width, 'width'); positive(anchor.height, 'height'); }
    if (anchor.kind === 'absolute') { nonNegative(anchor.x, 'x'); nonNegative(anchor.y, 'y'); positive(anchor.width, 'width'); positive(anchor.height, 'height'); }
}
function validatePoint(point) {
    if (!point || !Number.isSafeInteger(point.row) || point.row < 1 || point.row > 1_048_576
        || !Number.isSafeInteger(point.column) || point.column < 1 || point.column > 16_384) throw new RangeError('XLSX drawing marker is outside the worksheet');
    nonNegative(point.rowOffset ?? 0, 'rowOffset'); nonNegative(point.columnOffset ?? 0, 'columnOffset');
}
function positive(value, name) { if (!Number.isFinite(value) || value <= 0) throw new RangeError(`XLSX drawing ${name} must be positive`); }
function nonNegative(value, name) { if (!Number.isFinite(value) || value < 0) throw new RangeError(`XLSX drawing ${name} must be non-negative`); }
function validateText(value, name) { if (typeof value !== 'string' || value.length > 255 || /[\u0000-\u001F\u007F]/u.test(value)) throw new TypeError(`XLSX ${name} is invalid`); }
function relationshipsFor(entries, sourcePart) { return readXlsxPackageGraph(entries).relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships ?? []; }
function allocateRelationshipId(relationships, prefix) { const used = new Set(relationships.map(({ id }) => id)); let i = 1; while (used.has(`${prefix}${i}`)) i += 1; return `${prefix}${i}`; }
function uniquePart(entries, directory, prefix, extension) { let i = 1; while (entries.has(path.posix.join(directory, `${prefix}${i}${extension}`))) i += 1; return path.posix.join(directory, `${prefix}${i}${extension}`); }
function relative(source, target) { return path.posix.relative(path.posix.dirname(source), target); }
function relationshipPartPath(source) { return path.posix.join(path.posix.dirname(source), '_rels', `${path.posix.basename(source)}.rels`); }
function requiredWorksheetRoot(document, context) { const root = document.children.find((node) => node.kind === 'element'); if (!root || root.name.namespaceUri !== context.inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') throw new Error(`XLSX worksheet root is invalid: ${context.sheet.partPath}`); return root; }
function insertWorksheetChild(root, ns, element) { const order = xlsxWorksheetChildOrder(element.name.localName); const index = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === ns && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order); root.children.splice(index < 0 ? root.children.length : index, 0, element); }
function ensureNamespace(root, preferred, uri) { const existing = root.attributes.find(({ name, value }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.prefix === 'xmlns' && value === uri); if (existing) return existing.name.localName; let prefix = preferred; let i = 2; while (root.attributes.some(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.localName === prefix)) prefix = `${preferred}${i++}`; root.attributes.push({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: uri }); return prefix; }
function pixelsEmu(value) { return String(Math.round(value * EMU_PER_PIXEL)); }
function unqualified(name, value) { return { name: ooxmlName('', name, ''), value: String(value) }; }
function textElement(prefix, name, ns, value) { return ooxmlElement(ooxmlName(prefix, name, ns), [], [{ kind: 'text', value: String(value) }]); }
function valueElement(c, name, value) { return ooxmlElement(ooxmlName('c', name, c), [unqualified('val', value)]); }


// Keep the full series and references intact while a chart is filtered. A private
// extension lets other consumers ignore the selection without losing source data.
const chartMaskUri='urn:mokrew:xlsx:chart-selection:1';
function editChartSelection({root,area,ns,prefix},edit) {
    const series=findOoxmlElements(area,ns,'ser');
    const ids=series.map(s=>Number(getOoxmlAttribute(firstOoxmlElement(s,ns,'idx'),'','val')));
    if(!Array.isArray(edit.series)||!Array.isArray(edit.categories)||
        edit.series.some(id=>!ids.includes(id))||ids.every(id=>edit.series.includes(id))||
        edit.categories.length>10000||edit.categories.some(i=>!Number.isInteger(i)||i<0||i>=10000))
        throw new Error('请选择有效的系列和类别，并保留至少一个系列。');
    const chart=firstOoxmlElement(root,ns,'chart');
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

function editChartTitle({ns,root,prefix},title) {
    validateText(title,'chart title');
    const chart=firstOoxmlElement(root,ns,'chart');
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
        if(text)current.children.splice(current.children.indexOf(text),1,rich.children[0]);
        else current.children.unshift(rich.children[0]);
    }
}

function editChartSource(entries,chart,edit) {
    const {area,ns,context,prefix,root}=chart;
    const plots=childOoxmlElements(area,ns).filter(n=>n.name.localName.endsWith('Chart'));
    const [plot]=plots;
    if (plots.length!==1||!['barChart','lineChart','areaChart','pieChart','radarChart'].includes(plot.name.localName)||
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
    const owner=range.sheet?context.workbook.sheets.find(s=>s.name.toLowerCase()===range.sheet.toLowerCase()):context.sheet;
    if(!owner||owner.kind!=='worksheet')throw new Error('请选择本工作簿中的工作表。');
    const cell=(r,c)=>'$'+sheetColumn(c)+'$'+r;
    const ref=(r,c,r2=r,c2=c)=>"'"+owner.name.replaceAll("'","''")+"'!"+cell(r,c)+(r===r2&&c===c2?'':':'+cell(r2,c2));
    const read=chartReferenceReader(entries,context);
    const cat=edit.rows?ref(top-1,start.column+1,top-1,end.column):ref(top,start.column,end.row,start.column);
    const series=Array.from({length:count},(_,i)=>{
        const source=structuredClone(old[i]??old[0]);
        const value=edit.rows?ref(top+i,start.column+1,top+i,end.column):ref(top,start.column+1+i,end.row,start.column+1+i);
        const title=edit.rows?ref(top+i,start.column):top>1?ref(top-1,start.column+1+i):undefined;
        const keys=['idx','order','tx','cat','val','dPt'];
        const tail=source.children.filter(n=>n.kind==='element'&&!keys.includes(n.name.localName));
        const split=tail.findIndex(n=>['shape','smooth','extLst'].includes(n.name.localName));
        source.children=[
            ...['idx','order'].map(key=>ooxmlElement(ooxmlName(prefix,key,ns),[unqualified('val',i)])),
            ...(title?[referenceElement(ns,'tx','strRef',title,read(title),prefix)]:[]),
            ...tail.slice(0,split<0?tail.length:split),
            referenceElement(ns,'cat','strRef',cat,read(cat),prefix),
            referenceElement(ns,'val','numRef',value,read(value),prefix),
            ...(split<0?[]:tail.slice(split)),
        ];
        return source;
    });
    const first=plot.children.indexOf(old[0]);
    plot.children=plot.children.filter(n=>!old.includes(n));
    plot.children.splice(first,0,...series);
    editChartSelection(chart,{series:[],categories:[]});
}

// WPS uses the ordinal among plotted records for c:dPt. Keep the logical
// reference in the point extension whenever that ordinal differs. A hidden
// record goes after the visible ones, so no two records share a native index.
const sourcePointUri='urn:mokrew:xlsx:source-point:1';
function sourcePointIndex(point,ns) {
    const source=findOoxmlElements(point,sourcePointUri,'sourcePoint')[0];
    return Number(getOoxmlAttribute(source??firstOoxmlElement(point,ns,'idx'),'','val'));
}
function projectChartPointIndices(entries,{context,root,area,ns,prefix},seriesIndex) {
    if(firstOoxmlElement(root,ns,'pivotSource'))return;
    const flag=firstOoxmlElement(firstOoxmlElement(root,ns,'chart'),ns,'plotVisOnly');
    const visibleOnly=!flag||!['0','false'].includes(getOoxmlAttribute(flag,'','val'));
    const layouts=new Map();
    for(const series of findOoxmlElements(area,ns,'ser')){
        if(seriesIndex!==undefined&&Number(getOoxmlAttribute(firstOoxmlElement(series,ns,'idx'),'','val'))!==seriesIndex)continue;
        const points=childOoxmlElements(series,ns,'dPt');
        if(!points.length)continue;
        const values=firstOoxmlElement(series,ns,'val')??firstOoxmlElement(series,ns,'yVal');
        const formula=values&&findOoxmlElements(values,ns,'f')[0]?.children.filter(n=>n.kind==='text'||n.kind==='cdata').map(n=>n.value).join('');
        const range=formula&&sheetRange(formula.trim().replace(/^=/u,''));
        if(!range)continue;
        const {start,end}=range;
        if((end.row-start.row+1)*(end.column-start.column+1)>10000)continue;
        const sheet=range.sheet?context.workbook.sheets.find(s=>s.name.toLowerCase()===range.sheet.toLowerCase()):context.sheet;
        if(sheet?.kind!=='worksheet')continue;
        let axes=layouts.get(sheet.id);
        if(!axes){
            const model=parseXlsxWorksheetModel(entries,sheet.id);
            axes=sheetAxes({rows:model.rows.map(row=>({row:row.index,hidden:row.hidden,height:row.height})),columns:model.columnRanges});
            layouts.set(sheet.id,axes);
        }
        const visible=[],hidden=[];
        let index=0;
        for(let r=start.row;r<=end.row;r++)for(let c=start.column;c<=end.column;c++){
            const plotted=!visibleOnly||axes.rows.size(r)>0&&axes.columns.size(c)>0;
            (plotted?visible:hidden).push(index++);
        }
        const ordinals=new Map([...visible,...hidden].map((n,i)=>[n,i]));
        for(const point of points){
            const source=sourcePointIndex(point,ns),ordinal=ordinals.get(source);
            if(ordinal===undefined)continue;
            const idx=firstOoxmlElement(point,ns,'idx');
            if(!idx||ordinal===Number(getOoxmlAttribute(idx,'','val')))continue;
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

function editChartAppearance({root,area,ns,prefix},edit) {
    const dml=ns===OOXML_NAMESPACE.strictChart?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const a=ensureNamespace(root,'a',dml);
    const index=n=>Number(getOoxmlAttribute(firstOoxmlElement(n,ns,'idx'),'','val'));
    const match=findOoxmlElements(area,ns,'ser').filter(n=>index(n)===edit.seriesIndex);
    if(match.length!==1||!(edit.color===undefined&&typeof edit.shadow==='boolean')&&!/^#[\da-f]{6}$/iu.test(edit.color))throw new Error('请选择有效的系列和颜色。');
    let parent=match[0];
    const insert=(target,node,keys)=>{
        const pos=target.children.findIndex(n=>n.kind==='element'&&!keys.includes(n.name.localName));
        target.children.splice(pos<0?target.children.length:pos,0,node);
        return node;
    };
    if(edit.pointIndex!==undefined){
        if(!Number.isInteger(edit.pointIndex)||edit.pointIndex<0||edit.pointIndex>=10000)throw new Error('数据点无效。');
        parent=childOoxmlElements(parent,ns,'dPt').find(n=>sourcePointIndex(n,ns)===edit.pointIndex)??
            insert(parent,ooxmlElement(ooxmlName(prefix,'dPt',ns),[],[
                ooxmlElement(ooxmlName(prefix,'idx',ns),[unqualified('val',edit.pointIndex)])]),
            ['idx','order','tx','spPr','marker','invertIfNegative','pictureOptions','explosion','dPt']);
    }
    const shape=firstOoxmlElement(parent,ns,'spPr')??insert(parent,ooxmlElement(ooxmlName(prefix,'spPr',ns)),
        ['idx','order','tx','invertIfNegative','marker','bubble3D','explosion']);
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
                    ooxmlElement(ooxmlName(a,'alpha',dml),[unqualified('val','32000')])])]),
                ['blur','fillOverlay','glow','innerShdw']);
        }
        if(edit.color===undefined)return;
    }
    const target=edit.line?firstOoxmlElement(shape,dml,'ln')??insert(shape,ooxmlElement(ooxmlName(a,'ln',dml)),
        ['xfrm','prstGeom','custGeom','solidFill','noFill','gradFill','blipFill','pattFill','grpFill']):shape;
    target.children=target.children.filter(n=>n.kind!=='element'||!['noFill','solidFill','gradFill','blipFill','pattFill','grpFill'].includes(n.name.localName));
    insert(target,ooxmlElement(ooxmlName(a,'solidFill',dml),[],[
        ooxmlElement(ooxmlName(a,'srgbClr',dml),[unqualified('val',edit.color.slice(1).toUpperCase())])]),
        ['xfrm','prstGeom','custGeom']);
}
