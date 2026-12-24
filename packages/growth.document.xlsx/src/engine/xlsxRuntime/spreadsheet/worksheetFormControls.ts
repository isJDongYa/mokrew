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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { XlsxWorkbookSheetModel, XlsxWorksheetModel, XlsxWorksheetDrawing } from './spreadsheetTypes.js';
import type {
  OoxmlArchiveEntries, OoxmlEntrySource, OoxmlPackageModel, OoxmlXmlDocument, OoxmlXmlElement,
  OoxmlXmlNode,
} from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import { isList } from './array.js';
import { isDeepStrictEqual } from 'node:util';
import { posix } from 'node:path';
import { sheetAxes, sheetDrawingBox, sheetAddress, sheetColumn, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement,
    ooxmlName, parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { EXCEL_VML_NAMESPACE as excel, OFFICE_VML_NAMESPACE as office, VML_NAMESPACE as vml, getXlsxVmlShapeId } from './comments.js';
import { legacyIds, isGeneratedIdMap, scopedPrefix } from './legacyDrawingIds.js';
import { selectedXlsxVmlShapes } from './legacyDrawingValidation.js';
import { controlRemovalOwner, listWindow } from '../compatibility/controlHosts.js';
import { controlMarkerNamespace, listHostDefaults } from '../compatibility/controlMarkers.js';
import { controlSources, controlSettings, editableFormTypes as formTypes, propertyMime as controlsContentType, propertyNamespace as controlsNamespace } from './controlProperties.js';
import { projectRadioGroups } from '../ast/radioGroups.js';
import { parseXlsxObjectAnchor, xlsxMarkerValues } from './objectAnchor.js';
import { inspectXlsxPackage } from './package.js';
import { allocateXlsxPartPath, allocateXlsxRelationshipId } from './metadataPackage.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { requireWorksheetChildOrder, xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { assertWorkbookProtection } from './protection.js';

type Point = Parameters<typeof xlsxMarkerValues>[0];
export type DrawingAnchor = {kind:'twoCell';from:Point;to:Point} | {kind:'oneCell';from:Point;width:number;height:number} |
    {kind:'absolute';x:number;y:number;width:number;height:number};
type FormContext = ReturnType<typeof contextOf>;
type ControlKey = {sheetId:string;controlId:string};
export type AddControl = {
    kind?:string; sheetId:string; cell:string; name:string; controlType?:keyof typeof formTypes;
    anchor?:Exclude<DrawingAnchor,{kind:'absolute'}>; columnDigitWidth?:number;
};
export type ControlEdit = ControlKey & {
    kind?:string; name?:string; checked?:boolean; disabled?:boolean;
    value?:number; min?:number; max?:number; step?:number;
    items?:readonly string[]; inputRange?:string|null; linkedCell?:string;
};
type ControlCell = {
    kind:'sheet.setTypedCell'; sheetId:string; cell:string;
    content:{kind:'boolean';value:boolean}|{kind:'number';value:number};
};

const byLink = (rel: {targetMode:string;type:string} | undefined, role: string, owner: string) => rel?.targetMode === 'Internal' && rel.type === owner + '/' + role;
const attrs = (fields: Record<string, unknown>) => Object.entries(fields).map(([name,value])=>({name:ooxmlName('',name,''),value:String(value)}));
const element = (prefix: string,ns: string,local: string,fields: Record<string, unknown>={},children: OoxmlXmlNode[]=[])=>ooxmlElement(ooxmlName(prefix,local,ns),attrs(fields),children);
const text = (value: number | string | undefined | null) => [{kind:'text' as const,value:String(value)}];
const attr = (node: OoxmlXmlElement | undefined,name: string | undefined,ns='') => name===undefined?undefined:getOoxmlAttribute(node,ns,name);
const valueOf = (node: OoxmlXmlElement) => childOoxmlElements(node).length ? '' : node?.children.map(child=>child.kind==='text' ? child.value : '').join('') ?? '';
const rootOf = (document: OoxmlXmlDocument) => document.children.find(node=>node.kind==='element');
const read = (entries: OoxmlEntrySource,path: string) => readXlsxPartTree(entries, path);
const outgoing = (model: OoxmlPackageModel,part: string) => model.relationshipSets.find(set=>set.sourcePart===part)?.relationships ?? [];

// Form controls are passive local controls. Never resolve a macro callback.
const kindFor=(props: OoxmlXmlElement)=>Object.entries(formTypes).find(([,type])=>type===attr(props,'objectType'))?.[0];
const choices=(type: string | undefined)=>type==='list'||type==='combo';
const numericControl=(type: string | undefined)=>type==='scroll'||type==='spin';
// The list or numeric selector owns its display. Its accessible name lives on the
// control and non-visual drawing properties, not in text over the value or arrows.
export const hasXlsxControlCaption=(type: string | undefined)=>!choices(type)&&!numericControl(type);
const vmlItems=(prefix: string,items: readonly (string|undefined)[])=>items.map(val=>element(prefix,excel,'ListItem',{},text(val)));
const bounded=(value: unknown,low: number,high: number)=>{
    const n=Number(value);
    if(!Number.isInteger(n)||n<low||n>high)throw Error('控件的数值或范围无效。');
    return n;
};
export type WorksheetControl = Parameters<typeof projectRadioGroups>[0][number] & Partial<ReturnType<typeof controlSettings>> & {
    name:string; relationshipId:string; propertyPartPath:string; contentType?:string;
    disabled:boolean; shared?:boolean;
    resourceDiagnostic?:{code:string;partPath:string;relationshipId:string;message:string};
};
export function readXlsxWorksheetControls(entries: OoxmlArchiveEntries, root: OoxmlXmlElement | undefined, context: Pick<import('./spreadsheetDrawing.js').DrawingContext,'spreadsheetNamespace'|'worksheetPart'|'relationshipAttributeNamespace'|'documentRelationshipNamespace'>, model: OoxmlPackageModel) {
    const { spreadsheetNamespace: ns, worksheetPart: part, relationshipAttributeNamespace: r, documentRelationshipNamespace: owner } = context;
    const records = root && firstOoxmlElement(root,ns,'controls');
    if (!records) return new Map<string,WorksheetControl>();
    const rels=new Map(outgoing(model,part).map(item=>[item.id,item]));
    const controls=childOoxmlElements(records,ns,'control');
    const references=new Map<string|undefined,number>(),owners=new Map<string,number>();
    for (const node of controls) {
        const id=attr(node,'id',r);
        references.set(id,(references.get(id)??0)+1);
    }
    for (const set of model.relationshipSets) for (const link of set.relationships) {
        const target=link.resolvedTarget;
        if(target) owners.set(target,(owners.get(target)??0)+1);
    }
    const result=new Map(controls.flatMap<[string,WorksheetControl]>(record => {
        const id = attr(record,'shapeId'), link=attr(record,'id',r), rel = link ? rels.get(link) : undefined;
        if (!id || !rel || !byLink(rel,'ctrlProp',owner) || !entries.has(rel.resolvedTarget)) return [];
        const control = firstOoxmlElement(record,ns,'controlPr');
        const contentType=ooxmlContentTypeForPart(model.contentTypes,rel.resolvedTarget)?.toLowerCase();
        const common={id,name:attr(record,'name')??'',relationshipId:rel.id,propertyPartPath:rel.resolvedTarget,...optionalField('contentType', contentType),
            ...(control ? {anchor:parseXlsxObjectAnchor(control,true)} : {}),disabled:['1','true'].includes(attr(control,'disabled')??'')};
        try {
            if(contentType!==controlsContentType)throw Error('Invalid XLSX ctrlProp content type');
            const props=rootOf(read(entries,rel.resolvedTarget));
            if (!props) throw Error('Missing form control properties');
            const settings=controlSettings(props,control);
            const shared=references.get(rel.id)!==1||owners.get(rel.resolvedTarget)!==1;
            return [[id,{...common,...settings,...(shared&&{readOnly:true,shared:true})}]];
        } catch(error) {
            return [[id,{...common,kind:'unknown',readOnly:true,resourceDiagnostic:{
                code:'XLSX_CONTROL_PROPERTY',partPath:rel.resolvedTarget,relationshipId:rel.id,message:error instanceof Error ? error.message : String(error)}}]];
        }
    }));
    projectRadioGroups([...result.values()]);
    return result;
}
function contextOf(entries: Map<string, Uint8Array>, id: string) {
    const pack=inspectXlsxPackage(entries), workbook=parseXlsxWorkbookModel(entries);
    const sheet=workbook.sheets.find(item=>item.id===id);
    if (sheet?.kind!=='worksheet') throw Error('Choose a worksheet for the form control');
    const ns=pack.profile.spreadsheetml, r=pack.profile.relationshipAttributes, owner=pack.profile.documentRelationships;
    const sheetPart=sheet.partPath, document=read(entries,sheetPart), root=rootOf(document);
    if(!root)throw Error("Missing worksheet root");
    const model=readXlsxPackageGraph(entries);
    return {pack,workbook,sheet,ns,r,owner,sheetPart,document,root,rels:outgoing(model,sheetPart)};
}
function worksheetElement(ctx: FormContext, local: string) {
    const current=firstOoxmlElement(ctx.root,ctx.ns,local);
    if(current) return current;
    const node=element(ctx.root.name.prefix,ctx.ns,local);
    const next=ctx.root.children.findIndex((item)=>item.kind==='element' && item.name.namespaceUri===ctx.ns
        && (xlsxWorksheetChildOrder(item.name.localName) ?? Infinity)>requireWorksheetChildOrder(local));
    ctx.root.children.splice(next<0 ? ctx.root.children.length : next,0,node);
    return node;
}
function legacyDrawing(part:string,doc:OoxmlXmlDocument) {
    const root=rootOf(doc);
    if(!root)throw Error('Worksheet legacy drawing has no root');
    return {part,doc,root};
}
function openVml(entries: Map<string, Uint8Array>,ctx: FormContext, create: boolean) {
    const link=firstOoxmlElement(ctx.root,ctx.ns,'legacyDrawing');
    if(link) {
        const rel=ctx.rels.find(rel=>rel.id===attr(link,'id',ctx.r));
        if(!rel || !byLink(rel,'vmlDrawing',ctx.owner) || !entries.has(rel.resolvedTarget)) throw Error('Worksheet legacy drawing relationship is unavailable');
        const doc=read(entries,rel.resolvedTarget);
        return legacyDrawing(rel.resolvedTarget,doc);
    }
    if(!create) return;
    const directory=posix.join(posix.dirname(ctx.pack.parts.workbook),'drawings');
    let suffix=1, part: string;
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
    return legacyDrawing(part,doc);
}

// Controls and file attachments use the same worksheet marker representation.
// Keep the worksheet's EMUs and the legacy shape's pixel offsets in sync.
export function moveXlsxBoundObject(entries: Map<string, Uint8Array>, sheetId: string, target: XlsxWorksheetDrawing, model: XlsxWorksheetModel, anchor: DrawingAnchor, columnDigitWidth: number|undefined, offsets?: XlsxWorksheetDrawing['anchorSource']) {
    const attachment=target.kind==='attachment', id=String(target.numericId);
    const binding=attachment ? undefined : formBinding(entries,{sheetId,controlId:id});
    const ctx=binding?.ctx??contextOf(entries,sheetId);
    let record=binding?.record;
    if (attachment) {
        const group=firstOoxmlElement(ctx.root,ctx.ns,'oleObjects');
        const nodes=group && childOoxmlElements(group,ctx.ns,'oleObject').filter(node=>attr(node,'shapeId')===id);
        if (nodes?.length!==1 || !target.attachment || target.attachment.unavailable ||
            target.attachment.autoLoad || target.attachment.linked || target.attachment.external ||
            model.protection?.sheet && model.protection.objects)
            throw Error('工作表嵌入对象受保护或绑定不明确，未移动。');
        record=nodes[0];
    }
    const axes=sheetAxes({...model.layout,...model.format,rows:[...model.layout.rows.values()],columns:model.columnRanges,...optionalField('columnDigitWidth', columnDigitWidth)});
    const {start,width,height}=sheetDrawingBox(axes,anchor);
    if (!(width>0 && height>0)) throw Error('Invalid XLSX object anchor dimensions');
    const point=(x: number,y: number)=>{
        const column=axes.columns.at(x),row=axes.rows.at(y);
        return {column,row,columnOffset:x-axes.columns.offset(column),rowOffset:y-axes.rows.offset(row)};
    };
    const from=anchor.kind==='absolute'?point(start.x,start.y):anchor.from;
    const to=anchor.kind==='twoCell'?anchor.to:point(start.x+width,start.y+height);
    const presentation=record && firstOoxmlElement(record,ctx.ns,attachment?'objectPr':'controlPr');
    if (presentation) {
        const source=firstOoxmlElement(presentation,ctx.ns,'anchor');
        if (!source) throw Error('Missing form control anchor');
        const xdr=ctx.ns===OOXML_NAMESPACE.strictSpreadsheetml?OOXML_NAMESPACE.strictSpreadsheetDrawing:OOXML_NAMESPACE.spreadsheetDrawing;
        for (const [name,position] of [['from',from],['to',to]] as const) {
            const original=firstOoxmlElement(source,xdr,name) ?? (!attachment && firstOoxmlElement(source,controlMarkerNamespace(ctx.ns,xdr),name));
            const column=original && firstOoxmlElement(original,xdr,'col');
            if (!column) throw Error('控件或附件的定位标记不完整，未移动。');
            for (const [key,value] of Object.entries(xlsxMarkerValues(position,offsets?.[name]))) {
                const cell=firstOoxmlElement(original,xdr,key);
                if (!cell) throw Error('控件或附件的定位标记不完整，未移动。');
                if (Number(valueOf(cell))!==value) cell.children=text(value);
            }
        }
        writeXlsxPartTree(entries,ctx.sheetPart,ctx.document);
    }
    if (!binding) return;
    const {legacy,shape,client}=binding;
    if (!client || !legacy || !shape) return;
    const coords=(position: Point)=>[position.column-1,Math.round(position.columnOffset??0),position.row-1,Math.round(position.rowOffset??0)];
    let box=firstOoxmlElement(client,excel,'Anchor');
    if (!box) {
        box=element(client.name.prefix,excel,'Anchor');
        client.children.push(box);
    }
    box.children=text([...coords(from),...coords(to)].join(', '));
    const sizes=new Map([['margin-left',start.x],['margin-top',start.y],['width',width],['height',height]]);
    const style=(attr(shape,'style')??'').split(';').filter(item=>item && !sizes.has(itemAt(item.split(':'), 0).trim().toLowerCase()));
    for (const [name,pixels] of sizes) style.push(name+':'+(pixels*0.75)+'pt');
    setOoxmlAttribute(shape,ooxmlName('','style',''),style.join(';'));
    writeXlsxPartTree(entries,legacy.part,legacy.doc);
}

// The three representations of a native control share one pair of markers.
// Convert the pointer rectangle once, using the sheet's actual row and column sizes.
function controlBounds(entries: OoxmlArchiveEntries, edit: AddControl, start: Point, rows: number) {
    if (!edit.anchor) return {
        origin:{row:start.row,column:start.column},end:{row:start.row+rows,column:start.column+2},
        style:'position:absolute;width:100pt;height:15pt',wide:true,
    };
    const {kind,from}=edit.anchor;
    const to=kind==='twoCell'?edit.anchor.to:undefined;
    const offset=(value: number)=>Number.isSafeInteger(value)&&value>=0&&value<=1_000_000;
    const point=(p: Point)=>Number.isSafeInteger(p?.row)&&p.row>0&&p.row<=sheetLimits.rows&&
        Number.isSafeInteger(p.column)&&p.column>0&&p.column<=sheetLimits.columns&&
        offset(p.columnOffset??0)&&offset(p.rowOffset??0);
    if(edit.kind!=='sheet.addFormControl'||!point(from)||from.column!==start.column||from.row!==start.row||
        !(kind==='oneCell'||kind==='twoCell'&&to&&point(to)&&to.column>=from.column&&to.row>=from.row))
        throw Error('请选择有效的控件区域。');
    const model=parseXlsxWorksheetModel(entries,edit.sheetId);
    const axes=sheetAxes({...model.layout,...model.format,rows:[...model.layout.rows.values()],columns:model.columnRanges,...optionalField('columnDigitWidth', edit.columnDigitWidth)});
    const {start:{x,y},width,height}=sheetDrawingBox(axes,edit.anchor);
    // Document row heights are points. Distances between exact markers
    // can include fractions of a pixel even when both offsets are integers.
    const extent=(n: number)=>n>=2 && n<=1_000_000 && (kind==='twoCell'||Number.isSafeInteger(n));
    if(!extent(width)||!extent(height))throw Error('请选择有效的控件区域。');
    const marker=(left: number,top: number)=>{
        const column=axes.columns.at(left),row=axes.rows.at(top);
        if (column<1 || column>16384 || row<1 || row>1048576) throw Error('控件超出工作表。');
        return {column,row,columnOffset:Math.round(left-axes.columns.offset(column)),rowOffset:Math.round(top-axes.rows.offset(row))};
    };
    // Screen placement already supplied the exact endpoints. A one-cell
    // command instead specifies dimensions on the workbook's own axes.
    const origin=kind==='twoCell'?from:marker(x,y),end=kind==='twoCell'?edit.anchor.to:marker(x+width,y+height);
    if(origin.column!==start.column||origin.row!==start.row)throw Error('控件起点超出指定单元格。');
    const style='position:absolute;margin-left:'+x*.75+'pt;margin-top:'+y*.75+'pt;width:'+width*.75+'pt;height:'+height*.75+'pt';
    return {origin,end,style,wide:width>=height};
}

// A worksheet control has two presentations. The native VML object needs
// the host-control shape type even when its DrawingML peer is visible.
const hostTypeId='_x0000_t201';
function hostType(vp: string,op: string) {
    const path=element(vp,vml,'path',{shadowok:'f',strokeok:'f',fillok:'f'});
    setOoxmlAttribute(path,ooxmlName(op,'extrusionok',office),'f');
    setOoxmlAttribute(path,ooxmlName(op,'connecttype',office),'rect');
    const lock=element(op,office,'lock',{shapetype:'t'});
    setOoxmlAttribute(lock,ooxmlName(vp,'ext',vml),'edit');
    const type=element(vp,vml,'shapetype',{id:hostTypeId,coordsize:'21600,21600',path:'m,l,21600r21600,l21600,xe'},[
        element(vp,vml,'stroke',{joinstyle:'miter'}),path,lock,
    ]);
    setOoxmlAttribute(type,ooxmlName(op,'spt',office),'201');
    return type;
}

function formShapeType(root: OoxmlXmlElement,vp: string) {
    const id=hostTypeId;
    const existing=childOoxmlElements(root,vml,'shapetype').filter(node=>attr(node,'id')===id);
    if (existing.length) {
        if (existing.length!==1 || attr(existing[0],'spt',office)!=='201')
            throw Error('表单控件的形状类型重复或冲突，未添加控件。');
    } else {
        const op=scopedPrefix(root,office,'o');
        root.children.push(hostType(vp,op));
    }
    return '#'+id;
}

// A type is shared by every host control in this drawing. Release the
// private part only when the exact built-in definition is all that remains.
// Retain unknown attributes, comments, extension nodes and foreign types.
function containsVmlData(root: OoxmlXmlElement) {
    if (root.attributes.some(a=>a.name.namespaceUri!==OOXML_NAMESPACE.xmlns)) return true;
    const items=root.children.filter(node=>(node.kind!=='text'||node.value.trim())&&(node.kind!=='element'||!isGeneratedIdMap(node)));
    return items.length>0 && (items.length!==1 || !isDeepStrictEqual(items[0],hostType('v','o')));
}

export function insertXlsxCheckbox(entries: Map<string, Uint8Array>,edit: AddControl, addDrawing: (
    entries:Map<string,Uint8Array>,ctx:FormContext,command:AddControl,anchor:DrawingAnchor,shapeId:number
)=>string) {
    const ctx=contextOf(entries,edit.sheetId);
    if (ctx.ns!==OOXML_NAMESPACE.spreadsheetml) throw Error('Native legacy form controls require Transitional OOXML');
    const start=typeof edit.cell==='string' && sheetAddress(edit.cell);
    const name=edit.name;
    const type=edit.kind==='sheet.addFormControl'?edit.controlType:'checkbox';
    if(!type || !Object.hasOwn(formTypes,type))throw Error('请选择控件类型。');
    if (!start || start.row>=1_048_576 || start.column>16_382) throw Error('Choose a cell with room for the checkbox');
    if(typeof name!=='string' || !name.trim() || name.length>80 || /[\x00-\x1F]/u.test(name)) throw Error('Enter a valid checkbox caption');

    // Read the sheet geometry before creating a pending VML relationship.
    const rows=type==='list'||type==='group'?4:type==='button'?2:1;
    const {origin,end,style,wide}=controlBounds(entries,edit,start,rows);
    // Choose the track direction once on creation. Subsequent moves and
    // value edits must preserve the orientation stored by the author.
    const horizontal=type==='scroll' && wide;
    const listBox=type==='list'?listHostDefaults:undefined;
    if(end.row>1048576)throw Error('控件超出工作表。');
    const anchor:DrawingAnchor={kind:'twoCell',from:origin,to:end};
    const legacy=openVml(entries,ctx,true);
    if(!legacy) throw Error('Cannot create worksheet legacy drawing');
    const existingControls=controlSources(ctx.root);
    if(existingControls.group&&existingControls.wrapped)throw Error('此表的控件使用兼容分支，未追加新控件。');
    const controls=worksheetElement(ctx,'controls');
    const id=legacyIds(entries,ctx.sheetPart,legacy.part,legacy.root)();
    const shapeId=addDrawing(entries,ctx,edit,anchor,id);
    const legacyId='_x0000_s'+shapeId;
    const vp=scopedPrefix(legacy.root,vml,'v'), xp=scopedPrefix(legacy.root,excel,'x');
    const coords=(p: Point)=>[p.column-1,p.columnOffset??0,p.row-1,p.rowOffset??0];
    const checkbox=element(vp,vml,'shape',{id:legacyId,type:formShapeType(legacy.root,vp),style,filled:'f',stroked:'f'},[
        ...(hasXlsxControlCaption(type)?[element(vp,vml,'textbox',{},[element('','','div',{},text(name))])]:[]),
        element(xp,excel,'ClientData',{ObjectType:type==='checkbox'?'Checkbox':formTypes[type]},[
            element(xp,excel,'MoveWithCells'),element(xp,excel,'Anchor',{},text([...coords(origin),...coords(end)].join(', '))),
            element(xp,excel,'TextHAlign',{},text('Left')),
            ...(type==='group'?[]:[element(xp,excel,'TextVAlign',{},text('Center'))]),
            ...(['checkbox','radio'].includes(type)?[element(xp,excel,'Checked',{},text(0))]:[]),
            ...(numericControl(type)?['Val','Min','Max','Inc'].map((n,i)=>element(xp,excel,n,{},text([0,0,100,1][i]))):[]),
            ...(horizontal?[element(xp,excel,'Horiz')]:[]),
            ...(listBox?[
                // A single arrow scrolls one entry, independently of paging.
                element(xp,excel,'Inc',{},text(1)),
                element(xp,excel,'Page',{},text(listBox.rows)),
                element(xp,excel,'Dx',{},text(listBox.scrollWidth)),
            ]:[]),
            ...(choices(type)?[element(xp,excel,'Sel',{},text(1)),...vmlItems(xp,['1','2'])]:[]),
            ...(type==='combo'?[element(xp,excel,'DropLines',{},text(8))]:[]),
            element(xp,excel,'NoThreeD'),
        ]),
    ]);
    legacy.root.children.push(checkbox);
    writeXlsxPartTree(entries, legacy.part, legacy.doc);

    const ctrlPart=allocateXlsxPartPath(entries,posix.join(posix.dirname(ctx.pack.parts.workbook),'ctrlProps'),'ctrlProp');
    const config=numericControl(type)
        ? 'min="0" max="100" inc="1" val="0"'+(horizontal?' horiz="1"':'')
        : listBox ? `page="${listBox.rows}" dx="${listBox.scrollWidth}" sel="1"`
        : type==='combo' ? 'sel="1"' : '';
    const list=choices(type)?'<itemLst><item val="1"/><item val="2"/></itemLst>':'';
    writeXlsxTemplatePart(entries,ctrlPart,`<formControlPr xmlns="${controlsNamespace}" objectType="${formTypes[type]}" ${config} noThreeD="1">${list}</formControlPr>`);
    updateOoxmlContentTypes(entries,{overrides:{[ctrlPart]:controlsContentType}}, xlsxPartDrafts(entries));
    const rel=allocateXlsxRelationshipId(outgoing(readXlsxPackageGraph(entries),ctx.sheetPart).map(item=>item.id),'rIdFormControl');
    updateOoxmlRelationships(entries,ctx.sheetPart,{upsert:[{id:rel,type:ctx.owner+'/ctrlProp',target:posix.relative(posix.dirname(ctx.sheetPart),ctrlPart),targetMode:'Internal'}]}, xlsxPartDrafts(entries));
    const xdr=OOXML_NAMESPACE.spreadsheetDrawing, prefix=scopedPrefix(ctx.root,xdr,'xdr');
    const sp=ctx.root.name.prefix;
    const endpoints=controlMarkerNamespace(ctx.ns,xdr);
    const marker=(local: string,point: Point)=>element(endpoints===xdr?prefix:sp,endpoints,local,{},[
        element(prefix,xdr,'col',{},text(point.column-1)),element(prefix,xdr,'colOff',{},text((point.columnOffset??0)*9525)),
        element(prefix,xdr,'row',{},text(point.row-1)),element(prefix,xdr,'rowOff',{},text((point.rowOffset??0)*9525)),
    ]);
    const control=element(sp,ctx.ns,'control',{shapeId,name},[
        element(sp,ctx.ns,'controlPr',{defaultSize:'0',autoFill:'0',autoLine:'0',autoPict:'0'},[
            element(sp,ctx.ns,'anchor',{moveWithCells:'1'},[marker('from',origin),marker('to',end)]),
        ]),
    ]);
    setOoxmlAttribute(control,ooxmlName(scopedPrefix(ctx.root,ctx.r,'r'),'id',ctx.r),rel);
    // The DrawingML editor may have added a worksheet drawing reference during creation.
    const next=rootOf(read(entries,ctx.sheetPart));
    const drawing=next && firstOoxmlElement(next,ctx.ns,'drawing');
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

function linkedTarget(ctx: FormContext, address: string) {
    if(typeof address!=='string') return;
    const range=sheetRange(address);
    if(!range || range.start.row!==range.end.row || range.start.column!==range.end.column) return;
    const name=range.sheet?.toLowerCase();
    const sheet=name===undefined ? ctx.sheet : ctx.workbook.sheets.find(item=>item.name.toLowerCase()===name);
    if(sheet?.kind!=='worksheet') return;
    const cell=sheetColumn(range.start.column)+range.start.row;
    const qualified=sheet.id===ctx.sheet.id ? '' : "'" + sheet.name.replaceAll("'","''") + "'!";
    const absolute=qualified+'$'+sheetColumn(range.start.column)+'$'+range.start.row;
    return {sheet,cell,absolute,row:range.start.row,column:range.start.column};
}

// A structure edit relocates references, never the value of a bound cell.
// Only the selected worksheet, property and VML owners can mirror a binding.
const referenceFields=[
    ['linkedCell','fmlaLink','linkedCell'],['inputRange','fmlaRange','listFillRange'],
    ['groupLink','fmlaGroup'],['textSource','fmlaTxbx'],
] as const;
export function rebaseXlsxFormControls(entries: Map<string, Uint8Array>, workbook: Pick<ReturnType<typeof parseXlsxWorkbookModel>, "sheets">, rewrite: (address:string,sheet:XlsxWorkbookSheetModel) => string, current?: XlsxWorksheetModel) {
    const graph=readXlsxPackageGraph(entries);
    for (const sheet of workbook.sheets) {
        if (sheet.kind!=='worksheet' || !outgoing(graph,sheet.partPath).some(rel=>rel.type.endsWith('/ctrlProp'))) continue;
        const model=(sheet.id===current?.id ? current : parseXlsxWorksheetModel(entries,sheet.id));
        for (const {control} of [...model.drawings,...(model.standaloneControls??[])]) {
            if (!control) continue;
            const edits: Array<{address:string;property:typeof referenceFields[number][1];mirror:typeof referenceFields[number][2]}>=[];
            for (const [field,property,mirror] of referenceFields) {
                const address=control[field];
                if (!address) continue;
                const next=rewrite(address,sheet);
                if (next===address) continue;
                if (!sheetRange(next)) throw Error('结构编辑会使表单控件引用失效，请先修改绑定。');
                edits.push({address,property,mirror});
            }
            if (!edits.length) continue;
            if (control.readOnly) throw Error('只读控件的绑定将受影响，未更改。');
            const binding=formBinding(entries,{sheetId:sheet.id,controlId:control.id});
            const {ctx,document,part,props,presentation,client,legacy}=binding;
            // Preserve each producer's absolute flags and qualification. A stale
            // mirror must not silently bind to a different cell after the move.
            const mapped=(value: string,expected: string)=>{
                const a=sheetRange(value),b=sheetRange(expected);
                if (!a || !b || (a.sheet??sheet.name).toLowerCase()!==(b.sheet??sheet.name).toLowerCase() ||
                    !isDeepStrictEqual(a.start,b.start) || !isDeepStrictEqual(a.end,b.end))
                    throw Error('控件的多个绑定来源不一致，未更改。');
                return rewrite(value,sheet);
            };
            let properties=false,host=false,shape=false;
            for (const {address,property,mirror} of edits) {
                const source=attr(props,property);
                if (source!==undefined) {
                    setOoxmlAttribute(props,ooxmlName('',property,''),mapped(source,address));
                    properties=true;
                }
                const alias=mirror && presentation && attr(presentation,mirror);
                if (alias) {
                    setOoxmlAttribute(presentation,ooxmlName('',mirror,''),mapped(alias,address));
                    host=true;
                }
                if (!client) continue;
                const nodes=childOoxmlElements(client,excel,'F'+property.slice(1));
                if (nodes.length>1) throw Error('控件存在多个同名绑定，未更改。');
                if (!nodes.length) continue;
                const chunks=itemAt(nodes, 0).children.filter(n=>n.kind==='text' || n.kind==='cdata');
                const next=mapped(chunks.map(n=>n.value).join(''),address);
                replaceRunText(chunks,next);
                shape=true;
            }
            if (properties) writeXlsxPartTree(entries,part,document);
            if (host) writeXlsxPartTree(entries,ctx.sheetPart,ctx.document);
            if (shape && legacy) writeXlsxPartTree(entries,legacy.part,legacy.doc);
        }
    }
}

function formBinding(entries: Map<string, Uint8Array>,edit: ControlKey,remove=false) {
    const ctx=contextOf(entries,edit.sheetId);
    const id=String(edit.controlId);
    const {group,records:all,wrapped}=controlSources(ctx.root);
    const records=all.filter(node=>attr(node,'shapeId')===id);
    if(records?.length!==1) throw Error('请选择工作表上唯一的表单控件。');
    const record=itemAt(records, 0);
    const rel=ctx.rels.find(item=>item.id===attr(record,'id',ctx.r));
    const graph=readXlsxPackageGraph(entries);
    if(!rel || !byLink(rel,'ctrlProp',ctx.owner) || !entries.has(rel.resolvedTarget) ||
        ooxmlContentTypeForPart(graph.contentTypes,rel.resolvedTarget)?.toLowerCase()!==controlsContentType)
        throw Error('请选择工作表上的本地表单控件。');
    const part=rel.resolvedTarget, document=read(entries,part), props=rootOf(document);
    if(props?.name.namespaceUri!==controlsNamespace || props.name.localName!=='formControlPr' || !kindFor(props))
        throw Error('此控件类型不能编辑。');
    const presentation=firstOoxmlElement(record,ctx.ns,'controlPr');
    if(attr(presentation,'macro') || attr(props,'fmlaMacro')) throw Error('含有宏引用的控件已保留。');
    if(controlSettings(props,presentation).readOnly)throw Error('控件当前为只读，未更改。');
    if(!firstOoxmlElement(ctx.root,ctx.ns,'drawing')&&
       !parseXlsxWorksheetModel(entries,edit.sheetId).drawings.some(item=>item.control?.id===id))
        throw Error('未绑定绘图的表单控件仅能读取。');
    const edges=graph.relationshipSets.flatMap(set=>set.relationships).filter(item=>item.resolvedTarget===part);
    const shared=all.some(node=>node!==record && attr(node,'id',ctx.r)===rel.id);
    if(remove && wrapped && (shared || edges.length!==1 ||
        findOoxmlElements(ctx.root,ctx.ns,'control').length!==all.length))
        throw Error('控件有其他兼容引用，不能安全删除。');
    if (!remove && (shared || edges.length!==1)) throw Error('控件属性由多个对象共用，未更改。');
    const legacy=openVml(entries,ctx,false);
    if(legacy && graph.relationshipSets.flatMap(set=>set.relationships).filter(item=>item.resolvedTarget===legacy.part).length!==1)
        throw Error('旧式图形由多个对象共用，未更改。');
    const shapes=legacy && selectedXlsxVmlShapes(legacy.root).filter(item=>getXlsxVmlShapeId(item)==='_x0000_s'+id);
    const shape=shapes?.[0], client=shape && firstOoxmlElement(shape,excel,'ClientData');
    if ((shapes?.length??0)>1 || shape && (!client || attr(client,'ObjectType')?.toLowerCase()!==attr(props,'objectType')?.toLowerCase()
        || firstOoxmlElement(client,excel,'FmlaMacro'))) throw Error('控件与旧式图形的绑定不明确，已保留。');
    return {ctx,id,group,record,rel,part,document,props,presentation,legacy,shape,client,shared,edges};
}

// Keep existing run properties, wrapper elements and unrecognized extensions.
function replaceRunText(nodes: {value:string}[],name: string) {
    const chars=Array.from(name);
    for(const [index,node] of nodes.entries()) {
        const count=index===nodes.length-1?chars.length:Array.from(node.value).length;
        node.value=chars.splice(0,count).join('');
    }
}

function renameVmlControl(root: OoxmlXmlElement,shape: OoxmlXmlElement,previous: string | undefined,name: string,caption: boolean) {
    const spid=attr(shape,'spid',office);
    // Only a shape with a separate, verified spid may use its id as the
    // control name. Keep machine identifiers and independent aliases intact.
    if(spid && previous && attr(shape,'id')===previous && previous!==spid) {
        const key=(value: string | undefined)=>value?.normalize('NFC').toLowerCase();
        const next=key(name);
        if(/^_x0000_[st]\d+$/iu.test(name) || selectedXlsxVmlShapes(root).some(other=>
            other!==shape && [attr(other,'id'),getXlsxVmlShapeId(other)].some(id=>key(id)===next)))
            throw Error('控件名称与已有图形标识冲突。');
        setOoxmlAttribute(shape,ooxmlName('','id',''),name);
    }
    const label=caption && firstOoxmlElement(shape,vml,'textbox');
    if(!label)return;
    const nodes: {value:string}[]=[];
    function collect(parent: OoxmlXmlElement) {
        for(const node of parent.children) {
            if(node.kind==='text' && node.value.trim())nodes.push(node);
            if(node.kind==='element' && !node.name.namespaceUri &&
                ['div','p','font','span','b','i','u','strong','em'].includes(node.name.localName))collect(node);
        }
    }
    collect(label);
    if(nodes.length)replaceRunText(nodes,name);
    else if(!label.children.length)label.children=[element('','','div',{},text(name))];
}

function renameShape(entries: Map<string, Uint8Array>,ctx: FormContext,id: string,name: string,caption: boolean) {
    const link=firstOoxmlElement(ctx.root,ctx.ns,'drawing');
    const rel=link && ctx.rels.find(item=>item.id===attr(link,'id',ctx.r));
    if (!rel || !byLink(rel,'drawing',ctx.owner)) return;
    const document=read(entries,rel.resolvedTarget), root=rootOf(document);
    if(!root)throw Error('控件的绘图引用不明确。');
    const shapes=findOoxmlElements(root,root.name.namespaceUri,'sp').filter(shape=>
        attr(findOoxmlElements(shape,root.name.namespaceUri,'cNvPr')[0],'id')===id);
    if(shapes.length!==1) throw Error('控件的绘图引用不明确。');
    const props=itemAt(findOoxmlElements(itemAt(shapes, 0),root.name.namespaceUri,'cNvPr'), 0);
    setOoxmlAttribute(props,ooxmlName('','name',''),name);
    const body=caption && firstOoxmlElement(itemAt(shapes, 0),root.name.namespaceUri,'txBody');
    if(body) {
        const a=OOXML_NAMESPACE.drawingml;
        const nodes=childOoxmlElements(body,a,'p').flatMap(p=>childOoxmlElements(p,a,'r'))
            .flatMap(r=>childOoxmlElements(r,a,'t')).flatMap(t=>t.children.filter(n=>n.kind==='text'));
        replaceRunText(nodes,name);
    }
    writeXlsxPartTree(entries,rel.resolvedTarget,document);
}

// The return value is a one-based rank, not the shape ID. Removing a
// member must never select its successor or leave the group's link orphaned.
function reconcileRemovedControl(entries: Map<string, Uint8Array>,ctx: FormContext,model: XlsxWorksheetModel,removed: WorksheetControl) {
    if(removed.kind!=='radio' && removed.kind!=='group')return;
    const radios=(sheet: XlsxWorksheetModel)=>sheet.drawings.map(d=>d.control).filter(c=>c!==undefined).filter(c=>c.kind==='radio');
    const before=radios(model);
    if(removed.kind==='group') {
        const after=new Map(radios(parseXlsxWorksheetModel(entries,ctx.sheet.id)).map(c=>[c.id,c]));
        for(const previous of before) {
            const next=after.get(previous.id);
            if(!next || previous.groupIssue!==next.groupIssue || previous.radioIndex!==next.radioIndex ||
               previous.radioLinkId!==next.radioLinkId || previous.linkedCell!==next.linkedCell ||
               previous.groupControlId!==next.groupControlId && (previous.readOnly || next.groupControlId))
                throw Error('删除此分组框会合并或改变选项按钮分组，请先调整控件位置。');
        }
        return;
    }
    if(!removed.radioIndex || removed.readOnly)throw Error(removed.groupIssue??'无法确定选项按钮的分组。');
    if(!removed.linkedCell)return;
    const members=before.filter(c=>c.radioIndex && c.groupControlId===removed.groupControlId);
    if(members.length===1)return;
    const target=linkedTarget(ctx,removed.linkedCell);
    if(!target)throw Error('无法确定选项按钮的返回值单元格。');
    const sheetModel=(sheet: XlsxWorkbookSheetModel)=>sheet.id===ctx.sheet.id ? model : parseXlsxWorksheetModel(entries,sheet.id);
    const stored=sheetModel(target.sheet).cells.find(c=>c.reference===target.cell);
    const current=stored?.content?.kind==='number' ? stored.content.value : undefined;
    const transfer=removed.radioLinkId===removed.id;
    const shift=current!==undefined && Number.isInteger(current) && current>=removed.radioIndex && current<=members.length;
    if(!transfer && !shift)return;
    if(shift) {
        for(const sheet of ctx.workbook.sheets) {
            if(sheet.kind!=='worksheet')continue;
            for(const {control} of sheetModel(sheet).drawings) {
                if(!control?.linkedCell || sheet.id===ctx.sheet.id && members.includes(control))continue;
                const other=linkedTarget({...ctx,sheet},control.linkedCell);
                if(other?.sheet.id===target.sheet.id && other.cell===target.cell)
                    throw Error('其他控件共用此返回值单元格，不能更改选项编号。');
            }
        }
    }
    const keep=members.find(c=>c.id!==removed.id);
    if(!keep)throw Error('无法确定选项按钮的分组。');
    // Resolve the surviving owner from the new group. The ordinary binding
    // path checks protection, formula cells, disabled peers and cached values.
    const value=shift ? current===removed.radioIndex ? 0 : current-1 : undefined;
    return editXlsxCheckbox(entries,{kind:'sheet.setFormControlLink',sheetId:ctx.sheet.id,
        controlId:keep.id,linkedCell:removed.linkedCell},false,{...optionalField('value', value)});
}

export function deleteXlsxFormControl(entries: Map<string, Uint8Array>,edit: ControlKey,removeDrawing: (
    entries:Map<string,Uint8Array>, edit:{sheetId:string;drawingId:string}, target:XlsxWorksheetDrawing
)=>void) {
    const {ctx,id,record,group,rel,part,presentation,legacy,shape,shared,edges}=formBinding(entries,edit,true);
    const model=parseXlsxWorksheetModel(entries,edit.sheetId);
    const drawings=model.drawings.filter(item=>item.control?.id===id);
    const drawing=drawings[0];
    if (!group || !drawing?.control || drawings.length!==1 || model.protection?.sheet && model.protection.objects || attr(presentation,'id',ctx.r) ||
        (legacy && (!shape || !legacy.root.children.includes(shape)))) throw Error('控件有保护或附加引用，不能安全删除。');
    const container=controlRemovalOwner(ctx.root,group),item=controlRemovalOwner(group,record);
    group.children.splice(group.children.indexOf(item),1);
    if(!childOoxmlElements(group).length) ctx.root.children.splice(ctx.root.children.indexOf(container),1);
    if (shape && legacy) {
        legacy.root.children.splice(legacy.root.children.indexOf(shape),1);
        const graph=readXlsxPackageGraph(entries);
        if (containsVmlData(legacy.root) ||
            graph.relationshipSets.some(set=>set.sourcePart===legacy.part)) {
            writeXlsxPartTree(entries,legacy.part,legacy.doc);
        } else {
            const ref=firstOoxmlElement(ctx.root,ctx.ns,'legacyDrawing');
            const relationshipId=attr(ref,'id',ctx.r);
            if(!ref||!relationshipId) throw Error('Worksheet legacy drawing relationship is unavailable');
            ctx.root.children.splice(ctx.root.children.indexOf(ref),1);
            updateOoxmlRelationships(entries,ctx.sheetPart,{removeIds:[relationshipId]},xlsxPartDrafts(entries));
            entries.delete(legacy.part);
            updateOoxmlContentTypes(entries,{overrides:{[legacy.part]:null}},xlsxPartDrafts(entries));
        }
    }
    writeXlsxPartTree(entries,ctx.sheetPart,ctx.document);
    if(!shared) {
        updateOoxmlRelationships(entries,ctx.sheetPart,{removeIds:[rel.id]},xlsxPartDrafts(entries));
        if (edges.length===1) {
            entries.delete(part);
            updateOoxmlContentTypes(entries,{overrides:{[part]:null}},xlsxPartDrafts(entries));
        }
    }
    // The generic drawing remover still rejects all live controls and groups
    // with embedded children. Only this verified, detached shape may be removed.
    removeDrawing(entries,{sheetId:edit.sheetId,drawingId:drawing.id},drawing);
    return reconcileRemovedControl(entries,ctx,model,drawing.control);
}

export function editXlsxCheckbox(entries: Map<string, Uint8Array>,edit: ControlEdit,fromWorksheet=false,reindex: {value?: number} | undefined=undefined): ControlCell | undefined {
    const {ctx,id,record,part,document,props,presentation,legacy,shape,client}=formBinding(entries,edit);
    const type=kindFor(props),configure=edit.kind==='sheet.setFormControlProperties';
    const flag=type==='checkbox'||type==='radio', numeric=numericControl(type), list=choices(type);
    const bind=edit.kind==='sheet.setFormControlLink';
    const sourceChanged=list && configure && (edit.inputRange!==undefined || edit.items!==undefined);
    if(edit.kind==='sheet.setFormCheckboxState' && type!=='checkbox') throw Error('请选择复选框。');
    if(!configure && !flag && !numeric && !list) throw Error('此控件没有返回值。');
    if(!fromWorksheet && !configure && !bind && (flag && typeof edit.checked!=='boolean' ||
        ['1','true'].includes(attr(presentation,'disabled')??''))) throw Error('此控件不能更改状态。');
    if ((edit.items!==undefined || edit.inputRange!==undefined) && !list) throw Error('请选择列表或下拉控件。');
    if (bind && typeof edit.linkedCell!=='string') throw Error('Select one local return-value cell');
    let radio: WorksheetControl|undefined, members: WorksheetControl[]=[];
    if(type==='radio'&&!fromWorksheet) {
        // Resolve against the current worksheet, including earlier commands of
        // the same transaction. Never trust group or peer IDs from the caller.
        const model=parseXlsxWorksheetModel(entries,edit.sheetId);
        const controls=model.drawings.map(d=>d.control).filter(c=>c!==undefined).filter(c=>c.kind==='radio');
        radio=controls.find(c=>c.id===id);
        if(!radio?.radioIndex || radio.readOnly)throw Error(radio?.groupIssue??'无法确定选项按钮的分组。');
        const group=radio.groupControlId;
        members=controls.filter(c=>c.radioIndex && c.groupControlId===group);
        if(bind && radio.radioLinkId && radio.radioLinkId!==id)
            return editXlsxCheckbox(entries,{...edit,controlId:radio.radioLinkId},false,reindex);
    }
    const updates: Record<string, string|number|undefined>={};
    function set(field: string,value: number | string | undefined) {
        setOoxmlAttribute(props,ooxmlName('',field,''),value===undefined ? undefined : String(value));
        updates[field.charAt(0).toUpperCase()+field.slice(1)]=value;
    }
    if(configure) {
        if(edit.name!==undefined) {
            if(typeof edit.name!=='string'||!edit.name.trim()||edit.name.length>80||/[\x00-\x1F]/u.test(edit.name))throw Error('请填写有效控件名称。');
            const previous=attr(record,'name');
            if(previous!==edit.name) {
                const caption=hasXlsxControlCaption(type);
                if(shape&&legacy)renameVmlControl(legacy.root,shape,previous,edit.name,caption);
                renameShape(entries,ctx,id,edit.name,caption);
                setOoxmlAttribute(record,ooxmlName('','name',''),edit.name);
            }
        }
        if(edit.disabled!==undefined) {
            if(!presentation || typeof edit.disabled!=='boolean') throw Error('无法设置控件禁用状态。');
            // An enabled control uses the worksheet default and no VML disabled flag.
            setOoxmlAttribute(presentation,ooxmlName('','disabled',''),edit.disabled?'1':undefined);
            updates.Disabled=edit.disabled?'True':undefined;
        }
        if(numeric && [edit.min,edit.max,edit.step].some(item=>item!==undefined)) {
            const min=bounded(edit.min??attr(props,'min')??0,0,30000);
            const max=bounded(edit.max??attr(props,'max')??100,min,30000);
            set('min',min);set('max',max);set('inc',bounded(edit.step??attr(props,'inc')??1,0,30000));
        }
        if(sourceChanged) {
            const input=edit.inputRange||undefined;
            set('fmlaRange',input);
            if(presentation)setOoxmlAttribute(presentation,ooxmlName('','listFillRange',''),input);
        }
    }
    if(list && (configure || fromWorksheet) && edit.items!==undefined) {
        if(!isList(edit.items)||!edit.items.length||edit.items.length>256||edit.items.some(s=>typeof s!=='string'||s.length>32767||/[\x00-\x08\x0b\x0c\x0e-\x1F]/u.test(s)))
            throw Error('请填写有效列表项。');
        const old=firstOoxmlElement(props,controlsNamespace,'itemLst');
        const next=element(props.name.prefix,controlsNamespace,'itemLst',{},edit.items.map(val=>element(props.name.prefix,controlsNamespace,'item',{val})));
        if(old) {
            next.children.push(...childOoxmlElements(old).filter(node=>node.name.namespaceUri!==controlsNamespace || node.name.localName!=='item'));
            props.children.splice(props.children.indexOf(old),1,next);
        } else props.children.unshift(next);
    }
    const raw=bind ? edit.linkedCell?.trim() : radio?.linkedCell ?? attr(props,'fmlaLink') ?? attr(presentation,'linkedCell');
    const target=raw ? linkedTarget(ctx,raw) : undefined;
    const write=!fromWorksheet && (!reindex || reindex.value!==undefined) && (bind || !configure || (flag ? edit.checked!==undefined : edit.value!==undefined));
    if(raw && !target && write) throw Error('The form control return value requires one cell of this workbook');
    let current: number | boolean | undefined, checked=edit.checked, value=bind&&radio ? undefined : edit.value;
    const booleanLink=type==='checkbox';
    if(target && write) {
        const model=parseXlsxWorksheetModel(entries,target.sheet.id);
        const stored=model.cells.find(item=>item.reference===target.cell);
        if(stored?.formula || stored?.formulaMembership) throw Error('The checkbox return value cannot overwrite a formula');
        assertWorkbookProtection({workbook:ctx.workbook,worksheets:new Map([[target.sheet.id,model]])},entries,
            {kind:'sheet.setTypedCell',sheetId:target.sheet.id,cell:target.cell});
        const content=stored?.content;
        if(stored?.metadata || content && !['blank',booleanLink?'boolean':'number'].includes(content.kind))
            throw Error('控件不能覆盖返回值单元格中的其他数据。');
        if((booleanLink && content?.kind==='boolean') || (!booleanLink && content?.kind==='number')) {
            current=content.value;
            if(bind) {
                if(typeof current==='boolean') checked=current;
                else value=current;
            }
        }
    }
    const peers: { sheetId: string; controlId: string; checked: boolean; }[]=[];
    if(radio && write) {
        if(!bind && typeof checked!=='boolean')throw Error('请指定有效的选中状态。');
        const previous=members.find(c=>c.checked)?.radioIndex??0;
        if(bind)value=target ? reindex?.value??value??previous : previous;
        else value=checked?radio.radioIndex:previous===radio.radioIndex?0:previous;
        for(const member of members) {
            const selected=value===member.radioIndex;
            if(selected===member.checked && !member.mixed)continue;
            if(member.disabled || member.readOnly)throw Error('不能更改同组内已禁用或只读的选项按钮。');
            if(member.id!==id)peers.push({sheetId:edit.sheetId,controlId:member.id,checked:selected});
        }
        checked=value===radio.radioIndex;
    }
    if(flag && checked!==undefined) {
        if (typeof checked!=='boolean') throw Error('请指定有效的勾选状态。');
        setOoxmlAttribute(props,ooxmlName('','checked',''),checked?'Checked':undefined);
        updates.Checked=checked ? 1 : 0;
    }
    if(numeric || list) {
        const field=numeric?'val':'sel';
        const min=numeric?Number(attr(props,'min')??0):0;
        const range=list && sheetRange(attr(props,'fmlaRange')??attr(presentation,'listFillRange')??'');
        const max=numeric ? Number(attr(props,'max')??100) :
            range && (range.start.row===range.end.row || range.start.column===range.end.column)
                ? range.end.column-range.start.column+range.end.row-range.start.row+1
                : findOoxmlElements(props,controlsNamespace,'item').length;
        value=bounded(value??attr(props,field)??min,min,max);
        if(type==='list') {
            const {page,scrollPosition}=listWindow({page:attr(props,'page'),val:attr(props,'val')},client);
            const changed=value>0 && value!==Number(attr(props,'sel')??0);
            if(page && (sourceChanged || changed)) {
                // The first visible row is zero-based, the selection is one-based.
                // Scrolling without a new selection can leave it offscreen.
                const last=Math.max(0,max-page);
                if(sourceChanged)set('max',last);
                const top=changed ? Math.max(value-page,Math.min(scrollPosition,value-1)) : scrollPosition;
                const next=Math.min(last,top);
                if(next!==scrollPosition)set('val',next);
            }
        }
        set(field,value);
    }
    if(bind) {
        set('fmlaLink',target?.absolute);
        if(presentation) setOoxmlAttribute(presentation,ooxmlName('','linkedCell',''),target?.absolute);
    }
    if(bind || configure) writeXlsxPartTree(entries,ctx.sheetPart,ctx.document);
    writeXlsxPartTree(entries,part,document);
    if(client && legacy) {
        if(sourceChanged) {
            // ISO 29500-4 §19.4.2.36. Keep ordered duplicates only for inline
            // choices. Range-backed controls must read their source cells.
            const old=new Set(childOoxmlElements(client,excel,'ListItem'));
            client.children=client.children.filter(child=>child.kind!=='element'||!old.has(child));
            if(!attr(props,'fmlaRange') && !attr(presentation,'listFillRange')) {
                const items=firstOoxmlElement(props,controlsNamespace,'itemLst');
                if(items)client.children.push(...vmlItems(client.name.prefix,
                    childOoxmlElements(items,controlsNamespace,'item').map(item=>attr(item,'val'))));
            }
        }
        for (const [name,value] of Object.entries(updates)) {
            let node=firstOoxmlElement(client,excel,name);
            if (value===undefined) {
                if(node)client.children.splice(client.children.indexOf(node),1);
                continue;
            }
            if(!node) {
                node=element(client.name.prefix,excel,name);
                client.children.push(node);
            }
            if(valueOf(node)!==String(value)) node.children=text(value);
        }
        writeXlsxPartTree(entries,legacy.part,legacy.doc);
    }
    // Commit all hosts before publishing one typed edit for the linked cell.
    // Binding to an existing value needs no cell write or recalculation.
    for(const peer of peers)editXlsxCheckbox(entries,peer,true);
    if(target && write) {
        let content:ControlCell['content'];
        if (booleanLink) content={kind:'boolean',value:checked??attr(props,'checked')==='Checked'};
        else {
            if (value===undefined)throw Error('控件缺少返回值。');
            content={kind:'number',value};
        }
        if(content.value!==current)return {kind:'sheet.setTypedCell',sheetId:target.sheet.id,cell:target.cell,content};
    }
    return undefined;
}
