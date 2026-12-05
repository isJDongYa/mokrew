// @ts-nocheck
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix } from 'node:path';
import { sheetAddress, sheetColumn, sheetRange, sheetCellWritable } from '@mokrew/document/sheet-layout';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement,
    ooxmlName, parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { EXCEL_VML_NAMESPACE as excel, OFFICE_VML_NAMESPACE as office, VML_NAMESPACE as vml, getXlsxVmlShapeId } from './comments.js';
import { inspectXlsxPackage } from './package.js';
import { allocateXlsxPartPath, allocateXlsxRelationshipId } from './metadataPackage.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import { parseXlsxStylesModel, resolveXlsxCellFormat } from './styles.js';

const controlsNamespace = OOXML_NAMESPACE.spreadsheet2010DataValidation;
const controlsContentType = 'application/vnd.ms-excel.controlproperties+xml';
const byLink = (rel, role, owner) => rel?.targetMode === 'Internal' && rel.type === owner + '/' + role;
const attrs = fields => Object.entries(fields).map(([name,value])=>({name:ooxmlName('',name,''),value:String(value)}));
const element = (prefix,ns,local,fields={},children=[])=>ooxmlElement(ooxmlName(prefix,local,ns),attrs(fields),children);
const text = value => [{kind:'text',value:String(value)}];
const attr = (node,name,ns='') => getOoxmlAttribute(node,ns,name);
const valueOf = node => childOoxmlElements(node).length ? '' : node?.children.map(child=>child.kind==='text' ? child.value : '').join('') ?? '';
const rootOf = document => document.children.find(node=>node.kind==='element');
const read = (entries,path) => readXlsxPartTree(entries, path);
const outgoing = (model,part) => model.relationshipSets.find(set=>set.sourcePart===part)?.relationships ?? [];

export function readXlsxWorksheetControls(entries, root, context, model) {
    const { spreadsheetNamespace: ns, worksheetPart: part, relationshipAttributeNamespace: r, documentRelationshipNamespace: owner } = context;
    const records = firstOoxmlElement(root,ns,'controls');
    if (!records) return new Map();
    const rels = outgoing(model,part);
    return new Map(childOoxmlElements(records,ns,'control').flatMap(record => {
        const id = attr(record,'shapeId'), rel = rels.find(candidate=>candidate.id===attr(record,'id',r));
        if (!id || !byLink(rel,'ctrlProp',owner) || !entries.has(rel.resolvedTarget)) return [];
        const props = rootOf(read(entries,rel.resolvedTarget));
        if (props?.name.namespaceUri!==controlsNamespace || props.name.localName!=='formControlPr' || attr(props,'objectType')!=='CheckBox') return [];
        const control = firstOoxmlElement(record,ns,'controlPr');
        const state = attr(props,'checked');
        return [[id,{ id,name:attr(record,'name') ?? '',kind:'checkbox',checked:state==='Checked',mixed:state==='Mixed',
            linkedCell:attr(props,'fmlaLink') ?? attr(control,'linkedCell'), disabled:['1','true'].includes(attr(control,'disabled')) }]];
    }));
}
function contextOf(entries, id) {
    const pack=inspectXlsxPackage(entries), workbook=parseXlsxWorkbookModel(entries);
    const sheet=workbook.sheets.find(item=>item.id===id);
    if (sheet?.kind!=='worksheet') throw Error('Choose a worksheet for the form control');
    const ns=pack.profile.spreadsheetml, r=pack.profile.relationshipAttributes, owner=pack.profile.documentRelationships;
    const sheetPart=sheet.partPath, document=read(entries,sheetPart), root=rootOf(document);
    const model=readXlsxPackageGraph(entries);
    return {pack,workbook,sheet,ns,r,owner,sheetPart,document,root,rels:outgoing(model,sheetPart)};
}
function scopedPrefix(root, namespace, wanted) {
    const existing=root.attributes.find(item=>item.name.prefix==='xmlns' && item.value===namespace);
    if(existing) return existing.name.localName;
    let prefix=wanted;
    while(root.attributes.some(item=>item.name.namespaceUri===OOXML_NAMESPACE.xmlns && item.name.localName===prefix)) prefix+='x';
    setOoxmlAttribute(root,ooxmlName('xmlns',prefix,OOXML_NAMESPACE.xmlns),namespace);
    return prefix;
}
function worksheetElement(ctx, local) {
    const current=firstOoxmlElement(ctx.root,ctx.ns,local);
    if(current) return current;
    const node=element(ctx.root.name.prefix,ctx.ns,local);
    const next=ctx.root.children.findIndex(item=>item.kind==='element' && item.name.namespaceUri===ctx.ns
        && (xlsxWorksheetChildOrder(item.name.localName) ?? Infinity)>xlsxWorksheetChildOrder(local));
    ctx.root.children.splice(next<0 ? ctx.root.children.length : next,0,node);
    return node;
}
function openVml(entries,ctx, create) {
    const link=firstOoxmlElement(ctx.root,ctx.ns,'legacyDrawing');
    if(link) {
        const rel=ctx.rels.find(rel=>rel.id===attr(link,'id',ctx.r));
        if(!byLink(rel,'vmlDrawing',ctx.owner) || !entries.has(rel.resolvedTarget)) throw Error('Worksheet legacy drawing relationship is unavailable');
        const doc=read(entries,rel.resolvedTarget);
        return {part:rel.resolvedTarget,doc,root:rootOf(doc)};
    }
    if(!create) return;
    const directory=posix.join(posix.dirname(ctx.pack.parts.workbook),'drawings');
    let suffix=1, part;
    do {
        part=posix.join(directory,'vmlDrawing'+suffix+'.vml');
        suffix++;
    } while(entries.has(part));
    const doc=parseOoxmlXml(`<xml xmlns:v="${vml}" xmlns:o="${office}" xmlns:x="${excel}"/>`,part);
    writeXlsxPartTree(entries, part, doc);
    updateOoxmlContentTypes(entries,{overrides:{[part]:'application/vnd.openxmlformats-officedocument.vmlDrawing'}}, xlsxPartDrafts(entries));
    const id=allocateXlsxRelationshipId(ctx.rels.map(rel=>rel.id),'rIdFormVml');
    updateOoxmlRelationships(entries,ctx.sheetPart,{upsert:[{id,type:ctx.owner+'/vmlDrawing',target:posix.relative(posix.dirname(ctx.sheetPart),part),targetMode:'Internal'}]}, xlsxPartDrafts(entries));
    setOoxmlAttribute(worksheetElement(ctx,'legacyDrawing'),ooxmlName(scopedPrefix(ctx.root,ctx.r,'r'),'id',ctx.r),id);
    return {part,doc,root:rootOf(doc)};
}

export function insertXlsxCheckbox(entries,edit, addDrawing) {
    const ctx=contextOf(entries,edit.sheetId);
    if (ctx.ns!==OOXML_NAMESPACE.spreadsheetml) throw Error('Native legacy form controls require Transitional OOXML');
    const start=typeof edit.cell==='string' && sheetAddress(edit.cell);
    const name=edit.name;
    if (!start || start.row>=1_048_576 || start.column>16_382) throw Error('Choose a cell with room for the checkbox');
    if(typeof name!=='string' || !name.trim() || name.length>80 || /[\x00-\x1F]/u.test(name)) throw Error('Enter a valid checkbox caption');

    const legacy=openVml(entries,ctx,true);
    const controls=worksheetElement(ctx,'controls');
    const existing=childOoxmlElements(controls,ctx.ns,'control').map(record=>Number(attr(record,'shapeId')));
    const shapes=findOoxmlElements(legacy.root,vml,'shape').map(item=>Number(getXlsxVmlShapeId(item)?.replace(/^_x0000_s/u,'')));
    const ids=[...existing,...shapes].filter(Number.isSafeInteger);
    const origin={row:start.row,column:start.column}, end={row:start.row+1,column:start.column+2};
    const anchor={kind:'twoCell',from:origin,to:end};
    const shapeId=addDrawing(entries,ctx,edit,anchor,Math.max(1025,...ids.map(id=>id+1)));
    const legacyId='_x0000_s'+shapeId;
    const vp=scopedPrefix(legacy.root,vml,'v'), xp=scopedPrefix(legacy.root,excel,'x');
    const style='position:absolute;width:100pt;height:15pt';
    const checkbox=element(vp,vml,'shape',{id:legacyId,style,filled:'f',stroked:'f'},[
        element(vp,vml,'textbox',{},[element('','','div',{},text(name))]),
        element(xp,excel,'ClientData',{ObjectType:'Checkbox'},[
            element(xp,excel,'MoveWithCells'),element(xp,excel,'Anchor',{},text([origin.column-1,0,origin.row-1,0,end.column-1,0,end.row-1,0].join(', '))),
            element(xp,excel,'TextHAlign',{},text('Left')),element(xp,excel,'TextVAlign',{},text('Center')),
            element(xp,excel,'Checked',{},text(0)),element(xp,excel,'NoThreeD'),
        ]),
    ]);
    legacy.root.children.push(checkbox);
    writeXlsxPartTree(entries, legacy.part, legacy.doc);

    const ctrlPart=allocateXlsxPartPath(entries,posix.join(posix.dirname(ctx.pack.parts.workbook),'ctrlProps'),'ctrlProp');
    writeXlsxTemplatePart(entries,ctrlPart,`<formControlPr xmlns="${controlsNamespace}" objectType="CheckBox" checked="Unchecked" noThreeD="1"/>`);
    updateOoxmlContentTypes(entries,{overrides:{[ctrlPart]:controlsContentType}}, xlsxPartDrafts(entries));
    const rel=allocateXlsxRelationshipId(outgoing(readXlsxPackageGraph(entries),ctx.sheetPart).map(item=>item.id),'rIdFormControl');
    updateOoxmlRelationships(entries,ctx.sheetPart,{upsert:[{id:rel,type:ctx.owner+'/ctrlProp',target:posix.relative(posix.dirname(ctx.sheetPart),ctrlPart),targetMode:'Internal'}]}, xlsxPartDrafts(entries));
    const xdr=OOXML_NAMESPACE.spreadsheetDrawing, prefix=scopedPrefix(ctx.root,xdr,'xdr');
    const marker=(local,point)=>element(prefix,xdr,local,{},[
        element(prefix,xdr,'col',{},text(point.column-1)),element(prefix,xdr,'colOff',{},text(0)),
        element(prefix,xdr,'row',{},text(point.row-1)),element(prefix,xdr,'rowOff',{},text(0)),
    ]);
    const sp=ctx.root.name.prefix;
    const control=element(sp,ctx.ns,'control',{shapeId,name},[
        element(sp,ctx.ns,'controlPr',{defaultSize:'0',autoFill:'0',autoLine:'0',autoPict:'0'},[
            element(sp,ctx.ns,'anchor',{moveWithCells:'1'},[marker('from',origin),marker('to',end)]),
        ]),
    ]);
    setOoxmlAttribute(control,ooxmlName(scopedPrefix(ctx.root,ctx.r,'r'),'id',ctx.r),rel);
    // The DrawingML editor may have added a worksheet drawing reference during creation.
    const next=rootOf(read(entries,ctx.sheetPart));
    const drawing=firstOoxmlElement(next,ctx.ns,'drawing');
    if (drawing && !firstOoxmlElement(ctx.root,ctx.ns,'drawing')) {
        const ref=worksheetElement(ctx,'drawing');
        ref.attributes=drawing.attributes;
        const drawingRef=drawing.attributes.find(item=>item.name.namespaceUri===ctx.r);
        if(drawingRef) setOoxmlAttribute(ref,ooxmlName(scopedPrefix(ctx.root,ctx.r,'r'),'id',ctx.r),drawingRef.value);
    }
    controls.children.push(control);
    writeXlsxPartTree(entries, ctx.sheetPart, ctx.document);
    parseXlsxWorksheetModel(entries,edit.sheetId);
}

function linkedTarget(ctx, address) {
    if(typeof address!=='string') return;
    const range=sheetRange(address);
    if(!range || range.start.row!==range.end.row || range.start.column!==range.end.column) return;
    const sheet=range.sheet===undefined ? ctx.sheet : ctx.workbook.sheets.find(item=>item.name.toLowerCase()===range.sheet.toLowerCase());
    if(sheet?.kind!=='worksheet') return;
    const cell=sheetColumn(range.start.column)+range.start.row;
    const qualified=sheet.id===ctx.sheet.id ? '' : "'" + sheet.name.replaceAll("'","''") + "'!";
    const absolute=qualified+'$'+sheetColumn(range.start.column)+'$'+range.start.row;
    return {sheet,cell,absolute,row:range.start.row,column:range.start.column};
}

export function editXlsxCheckbox(entries,edit) {
    const ctx=contextOf(entries,edit.sheetId);
    const id=String(edit.controlId);
    const entriesRoot=firstOoxmlElement(ctx.root,ctx.ns,'controls');
    const record=childOoxmlElements(entriesRoot,ctx.ns,'control').find(item=>attr(item,'shapeId')===id);
    const rel=record && ctx.rels.find(item=>item.id===attr(record,'id',ctx.r));
    if(!byLink(rel,'ctrlProp',ctx.owner) || !entries.has(rel.resolvedTarget)) throw Error('Select an existing worksheet form checkbox');
    const part=rel.resolvedTarget, document=read(entries,part), props=rootOf(document);
    if(props?.name.namespaceUri!==controlsNamespace || props.name.localName!=='formControlPr' || attr(props,'objectType')!=='CheckBox')
        throw Error('This form control is not a worksheet checkbox');
    const presentation=firstOoxmlElement(record,ctx.ns,'controlPr');
    const bind=edit.kind==='sheet.setFormControlLink';
    if(bind && (typeof edit.linkedCell!=='string' || !edit.linkedCell.trim())) throw Error('Select one local return-value cell');
    if(!bind && (typeof edit.checked!=='boolean' || ['1','true'].includes(attr(presentation,'disabled')))) throw Error('This checkbox cannot change its state');
    const raw=bind ? edit.linkedCell : attr(props,'fmlaLink') ?? attr(presentation,'linkedCell');
    const target=raw && linkedTarget(ctx,raw);
    if(raw && !target) throw Error('The form control return value requires one cell of this workbook');
    let checked=bind ? attr(props,'checked')==='Checked' : edit.checked;
    if(target) {
        const model=parseXlsxWorksheetModel(entries,target.sheet.id);
        const stored=model.cells.find(item=>item.reference===target.cell);
        if(stored?.formula || stored?.formulaMembership) throw Error('The checkbox return value cannot overwrite a formula');
        if(model.protection?.sheet) {
            const row=model.rows.find(item=>item.index===target.row && item.customFormat);
            const column=model.columnRanges.find(item=>item.min<=target.column && item.max>=target.column);
            const style=model.cellPresentations.get(target.cell)?.resolvedStyle
                ?? resolveXlsxCellFormat(parseXlsxStylesModel(entries),row?.styleIndex ?? column?.styleIndex ?? 0);
            if(!sheetCellWritable(true,model.protectedRanges,target.row,target.column,style?.protection?.locked!==false)) {
                throw Error('The checkbox return-value cell is protected');
            }
        }
        if(bind && stored?.content?.kind==='boolean') checked=stored.content.value;
    }
    setOoxmlAttribute(props,ooxmlName('','checked',''),checked ? 'Checked' : 'Unchecked');
    if(bind) {
        setOoxmlAttribute(props,ooxmlName('','fmlaLink',''),target.absolute);
        if(presentation) setOoxmlAttribute(presentation,ooxmlName('','linkedCell',''),target.absolute);
        writeXlsxPartTree(entries, ctx.sheetPart, ctx.document);
    }
    writeXlsxPartTree(entries, part, document);
    const legacy=openVml(entries,ctx,false);
    const shape=legacy && findOoxmlElements(legacy.root,vml,'shape').find(item=>getXlsxVmlShapeId(item)==='_x0000_s'+id);
    const client=firstOoxmlElement(shape,excel,'ClientData');
    if(client) {
        const assign=(name,value)=>{
            let node=firstOoxmlElement(client,excel,name);
            if(!node) {
                node=element(client.name.prefix,excel,name);
                client.children.push(node);
            }
            if(valueOf(node)!==String(value)) node.children=text(value);
        };
        assign('Checked',checked ? 1 : 0);
        if(bind) assign('FmlaLink',target.absolute);
        writeXlsxPartTree(entries, legacy.part, legacy.doc);
    }
    if(target) {
        applyXlsxWorksheetTypedCellEdit(entries,{sheetId:target.sheet.id,cell:target.cell, content:{kind:'boolean',value:checked}});
        invalidateXlsxCalculationChain(entries);
    }
}
