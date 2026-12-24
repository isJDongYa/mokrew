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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { parseOfficeMathElement } from '@mokrew/document/opc/ooxml/office-math';
import type { parseInkMl } from '@mokrew/document/opc/ooxml/ink-ml';
import type { NativeElement as Element } from './ast/wordNodes.js';

export const selectedChartRelationship = Symbol('selected DOCX chart relationship');
export const chartExNamespace='http://schemas.microsoft.com/office/drawing/2014/chartex';
const family=(chart:string) => chart===ns.strictChart
  ? {drawing:ns.strictDrawingml,relations:ns.strictRelationshipAttributes,shapes:'http://purl.oclc.org/ooxml/drawingml/chartDrawing'}
  : {drawing:ns.drawingml,relations:ns.relationshipAttributes,shapes:ns.chartDrawing};
const elements=(node?:Element) => node?.children.filter((child):child is Element=>child.kind==='element') ?? [];
function one(node:Element|undefined,namespace:string,tag:string) {
  const found=elements(node).filter(c=>c.name.namespaceUri===namespace && c.name.localName===tag);
  return found.length===1 ? found[0] : undefined;
}
const attr=(n:Element|undefined,a:string):string|undefined=>getOoxmlAttribute(n,'',a);
const local=(node?:Element)=>node?.name.localName;

// Distinguish c:chart under a:graphicData from the unrelated CT_Chart in
// the destination part. ChartEx has its own existing reader and writer.
export function wordChartReferenceIssue(placement:Element|undefined,ref:Element,type?:string) {
  const chart=ref.name.namespaceUri;
  if (chart===chartExNamespace) {
    const source=placement?.name.namespaceUri;
    if (source!==ns.wordprocessingDrawing && source!==ns.strictWordprocessingDrawing) return 'chart-host';
    const {drawing,relations}=family(source===ns.strictWordprocessingDrawing ? ns.strictChart : ns.chart);
    const data=one(one(placement,drawing,'graphic'),drawing,'graphicData');
    if (!data || one(data,chart,'chart')!==ref || attr(data,'uri')!==chart) return 'chart-host';
    if (!getOoxmlAttribute(ref,relations,'id') || elements(ref).length) return 'chart-reference';
    if (type && type!=='http://schemas.microsoft.com/office/2014/relationships/chartEx') return 'chart-relationship-type';
    return;
  }
  if (chart!==ns.chart && chart!==ns.strictChart) return 'chart-namespace';
  const {drawing,relations}=family(chart);
  const data=one(one(placement,drawing,'graphic'),drawing,'graphicData');
  if (!data || one(data,chart,'chart')!==ref || attr(data,'uri')!==chart) return 'chart-host';
  if (!getOoxmlAttribute(ref,relations,'id') || elements(ref).length) return 'chart-reference';
  if (type && type!==relations+'/chart') return 'chart-relationship-type';
  return undefined;
}

export function chartDrawingLink(root:Element) {
  const chart=root.name.namespaceUri;
  const nodes=elements(root).filter(n=>local(n)==='userShapes' && n.name.namespaceUri===chart);
  if (!nodes.length) return;
  const {relations}=family(chart);
  const id=nodes.length===1 && !elements(nodes[0]).length && getOoxmlAttribute(nodes[0],relations,'id');
  return {id:typeof id==='string'?id:'',type:relations+'/chartUserShapes'};
}
const objects=new Map([['sp','nvSpPr'],['pic','nvPicPr'],['cxnSp','nvCxnSpPr'],['grpSp','nvGrpSpPr'],['graphicFrame','nvGraphicFramePr']]);
const objectKinds=new Map([
  ['sp',{nonVisual:'cNvSpPr',contents:['spPr','style?','txBody?']}],
  ['pic',{nonVisual:'cNvPicPr',contents:['blipFill','spPr','style?']}],
  ['cxnSp',{nonVisual:'cNvCxnSpPr',contents:['spPr','style?']}],
  ['grpSp',{nonVisual:'cNvGrpSpPr',contents:['grpSpPr']}],
  ['graphicFrame',{nonVisual:'cNvGraphicFramePr',contents:['xfrm','a:graphic']}],
]);
function flag(shape:Element,key:string,fallback:boolean) {
  const value=attr(shape,key)?.trim();
  if(value===undefined)return fallback;
  if(value==='true'||value==='1')return true;
  if(value==='false'||value==='0')return false;
  throw new Error('Invalid chart drawing '+key);
}
const tableNamespace='http://schemas.microsoft.com/office/drawing/2014/main';
const tableIds={colId:'{9D8B030D-6E8A-4147-A177-3AD203B41FA5}',rowId:'{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}'};
type Axis={node:Element; marker:Element; id:number; extent:number};
type Row=Axis & {cells:Element[]};
type Table={grid:Element; table:Element; columns:Axis[]; rows:Row[]};
type TableChange={operation:'insertColumn'|'moveRowUp'|'moveRowDown'|'copyRow'; targetId:number};

function tableAxis(node:Element,main:string,kind:keyof typeof tableIds):Axis|undefined {
  const list=one(node,main,'extLst');
  const ids=elements(list).filter(n=>n.name.namespaceUri===main && local(n)==='ext' && attr(n,'uri')?.toUpperCase()===tableIds[kind]);
  const marker=one(ids[0],tableNamespace,kind);
  if (!marker || ids.length!==1 || elements(ids[0]).length!==1 || elements(marker).length) return;
  const raw=attr(marker,'val')?.trim();
  const extent=attr(node,kind==='rowId'?'h':'w')?.trim();
  if (!raw || !/^(?:\+?\d+|-0+)$/u.test(raw) || Number(raw)>4294967295 ||
      !extent || !/^\+?\d+$/u.test(extent) || Number(extent)>27273042316900) return;
  return {node,marker,id:Number(raw),extent:Number(extent)};
}

function tableModel(frame:Element,main:string):Table|undefined {
  const data=one(one(frame,main,'graphic'),main,'graphicData');
  const table=one(data,main,'tbl');
  const grid=one(table,main,'tblGrid');
  if (!table || !grid || attr(data,'uri')!==main.replace(/main$/u,'table') || elements(data).length!==1) return;
  const columns:Axis[]=[],rows:Row[]=[];
  const copyable=(axis:Axis)=>{
    const pending=[axis.node];
    for (let i=0;i<pending.length;++i){
      const child=itemAt(pending, i);
      if (child!==axis.marker && (child.name.namespaceUri!==main || local(child)==='fld' ||
          child.attributes.some(a=>a.name.localName==='id' && a.name.namespaceUri===''))) return false;
      for (const item of elements(child)) pending.push(item);
    }
    return true;
  };
  const columnIds=new Set<number>(),rowIds=new Set<number>();
  for (const node of elements(grid)) {
    const col=tableAxis(node,main,'colId');
    if (node.name.namespaceUri!==main || local(node)!=='gridCol' || !col || !copyable(col) || columnIds.has(col.id)) return;
    columnIds.add(col.id);
    columns.push(col);
  }
  if (!columns.length) return;
  for (const node of elements(table)) {
    if (node.name.namespaceUri===main && ['tblPr','tblGrid'].includes(node.name.localName)) continue;
    const row=tableAxis(node,main,'rowId');
    if (node.name.namespaceUri!==main || local(node)!=='tr' || !row || !copyable(row) || rowIds.has(row.id)) return;
    const cells=elements(node).filter(n=>n.name.namespaceUri===main && local(n)==='tc');
    if (cells.length!==columns.length || elements(node).length!==cells.length+1 || cells.some(c=>
      ['gridSpan','rowSpan'].some(k=>(attr(c,k)??'1')!=='1') || ['hMerge','vMerge'].some(k=>!['0','false'].includes(attr(c,k)??'0')))) return;
    rowIds.add(row.id);
    rows.push({...row,cells});
  }
  if (rows.length) return {grid,table,columns,rows};
  return undefined;
}

function tableSummary(model:Table,main:string) {
  const children=(n:Element|undefined,name:string)=>elements(n).filter(c=>c.name.namespaceUri===main && local(c)===name);
  const content=(cell:Element)=>children(one(cell,main,'txBody'),'p').map(p=>elements(p).map(run=>{
    if (run.name.namespaceUri!==main) return '';
    if (local(run)==='br') return '\n';
    if (local(run)!=='r' && local(run)!=='fld') return '';
    return one(run,main,'t')?.children.map(n=>n.kind==='text'?n.value:'').join('')??'';
  }).join('')).join('\n');
  return {columns:model.columns.map(c=>({id:c.id,width:c.extent})),
    rows:model.rows.map(r=>({id:r.id,height:r.extent,cells:r.cells.map(content)}))};
}

function editTable(model:Table,main:string,request:TableChange) {
  if (!request || Object.keys(request).some(k=>!['operation','targetId'].includes(k))) throw new TypeError('Invalid table request');
  const {operation,targetId}=request;
  const {table,grid,columns,rows}=model;
  const insert=(parent:Element,current:Element,next:Element)=>parent.children.splice(parent.children.indexOf(current)+1,0,next);
  const replace=(node:Element,key:string,value:number)=>setOoxmlAttribute(node,ooxmlName('',key,''),String(value));
  const duplicate=(axis:Axis,kind:keyof typeof tableIds)=>{
    if (axis.extent<2) throw new Error('Not enough space to divide the table');
    const copy=cloneOoxmlNode(axis.node);
    const next=tableAxis(copy,main,kind);
    const taken=new Set([...columns,...rows].map(e=>e.id));
    let id=1;
    while (taken.has(id)) id++;
    if (!next) throw new Error('Missing DOCX chart marker');
    replace(next.marker,'val',id);
    const key=kind==='colId'?'w':'h';
    const extent=Math.floor(axis.extent/2);
    replace(axis.node,key,axis.extent-extent);
    replace(copy,key,extent);
    return copy;
  };
  if (operation==='insertColumn'){
    const index=columns.findIndex(c=>c.id===targetId);
    if (index<0) throw new Error('Unknown table column');
    const col=itemAt(columns, index);
    insert(grid,col.node,duplicate(col,'colId'));
    const create=(tag:string,children:Element[]=[]):Element=>({kind:'element',name:ooxmlName(table.name.prefix,tag,main),attributes:[],children});
    for (const row of rows) insert(row.node,itemAt(row.cells, index),create('tc',[
      create('txBody',[create('bodyPr'),create('lstStyle'),create('p')]),create('tcPr'),
    ]));
    return;
  }
  const index=rows.findIndex(r=>r.id===targetId);
  if (index<0) throw new Error('Unknown table row');
  const row=itemAt(rows, index);
  if (operation==='copyRow') {
    insert(table,row.node,duplicate(row,'rowId'));
    return;
  }
  const other=operation==='moveRowUp'?rows[index-1]:operation==='moveRowDown'?rows[index+1]:undefined;
  if (!other) throw new Error('No adjacent row in this direction');
  const i=table.children.indexOf(row.node),j=table.children.indexOf(other.node);
  table.children[i]=other.node; table.children[j]=row.node;
}

const contentNamespace='http://schemas.microsoft.com/office/drawing/2010/chartDrawing';
type ResolveInk=(id:string)=>ReturnType<typeof parseInkMl>;
type ContentIdentity={id:string;name:string;relationshipId:string};
type Content={node:Element;parent:Element;value:ContentIdentity & {published:boolean;mode?:string;locked:boolean;ink?:ReturnType<typeof parseInkMl>;
  offset?:{x:number;y:number};extent?:{cx:number;cy:number}}};
type Projection={native:(node:Element)=>Element;resolve?:ResolveInk};

function drawingProjection(root:Element,namespace:string,resolve?:ResolveInk){
  const sources=new WeakMap<Element,Element>();
  const {shapes,drawing,relations}=family(namespace);
  const supported=new Set([namespace,shapes,drawing,relations,ns.drawing2010,contentNamespace,tableNamespace,ns.math,ns.strictMath]);
  const projected=processMarkupCompatibility({kind:'document',children:[root]},supported,{
    validateOrder:true,
    onElement(source:Element,view:Element){sources.set(view,source)},
  });
  const native=(node:Element)=>{
    const original=sources.get(node);
    if (!original) throw new Error('Missing chart drawing source');
    return original;
  };
  const selected=projected.children[0];
  if (selected?.kind !== 'element') throw new Error('Missing active chart drawing');
  return {root:selected,view:{native,...optionalField('resolve', resolve)}};
}

function chartContent(node:Element,parent:Element,namespace:string,view:Projection):Content {
  const {drawing,relations}=family(namespace);
  const fields=['nvContentPartPr','nvPr','xfrm','extLst'];
  let previous=-1;
  for (const part of elements(node)){
    const index=fields.indexOf(part.name.localName);
    if (part.name.namespaceUri!==contentNamespace || index<=previous) throw new Error('Unexpected chart content properties');
    previous=index;
  }
  const props=one(node,contentNamespace,itemAt(fields, 0));
  const descriptor=one(props,contentNamespace,'cNvPr');
  const options=one(props,contentNamespace,'cNvContentPartPr');
  const restrictions=one(options,ns.drawing2010,'cpLocks');
  const publishing=one(node,contentNamespace,'nvPr');
  const transform=one(node,contentNamespace,'xfrm');
  const relationshipId=getOoxmlAttribute(node,relations,'id');
  const id=attr(descriptor,'id'),name=attr(descriptor,'name'),mode=attr(node,'bwMode');
  if (!relationshipId || props && (!descriptor || elements(props)[0]!==descriptor ||
       elements(props).length!==(options?2:1) || !id || !/^\+?\d+$/u.test(id.trim()) || Number(id)>4294967295 || name===undefined) ||
      options && elements(options).filter(c=>local(c)==='cpLocks').length!==(restrictions?1:0) ||
      mode!==undefined && !['clr','auto','gray','ltGray','invGray','grayWhite','blackGray','blackWhite','black','white','hidden'].includes(mode))
    throw new Error('Invalid chart content reference');
  const number=(element:Element,key:string,signed=false)=>{
    const raw=attr(element,key)?.trim();
    if (!raw || !/^[+-]?\d+$/u.test(raw) || +raw<(signed?-27273042329600:0) || +raw>27273042316900)
      throw new Error('Invalid chart content coordinate');
    return Number(raw);
  };
  const position=one(transform,drawing,'off'),size=one(transform,drawing,'ext');
  if (elements(transform).length!==Number(!!position)+Number(!!size) || position && elements(transform)[0]!==position)
    throw new Error('Unexpected chart content transform');
  const source=view.native(node);
  const locked=!id || !view.native(parent).children.includes(source) || !!restrictions && flag(restrictions,'noSelect',false);
  const ink=view.resolve?.(relationshipId);
  return {node:source,parent:view.native(parent),value:{id:id??'',name:name??'',relationshipId,locked,published:!!publishing && flag(publishing,'fPublished',false),
    ...(mode?{mode}:{}),...(position?{offset:{x:number(position,'x',true),y:number(position,'y',true)}}:{}),
    ...(size?{extent:{cx:number(size,'cx'),cy:number(size,'cy')}}:{}),...(ink?{ink}:{})}};
}

function chartEquations(body:Element|undefined,drawing:string) {
  const math=drawing===ns.strictDrawingml?ns.strictMath:ns.math;
  const result:Array<Array<{text:string}|{ast:ReturnType<typeof parseOfficeMathElement>}>>=[];
  for (const paragraph of elements(body)) {
    if (paragraph.name.namespaceUri!==drawing || local(paragraph)!=='p') continue;
    const parts:typeof result[number]=[];
    let formula=false;
    for(const run of elements(paragraph)){
      if (run.name.namespaceUri===drawing) {
        if (local(run)==='br') parts.push({text:'\n'});
        if (local(run)==='r' || local(run)==='fld'){
          const text=one(run,drawing,'t')?.children.map(c=>c.kind==='text'?c.value:'').join('');
          if (text) parts.push({text});
        }
      } else if(run.name.namespaceUri===ns.drawing2010 && local(run)==='m') {
        const [equation,...siblings]=elements(run);
        if (!equation || siblings.length || equation.name.namespaceUri!==math || !['oMath','oMathPara'].includes(equation.name.localName))
          throw new Error('Invalid chart math root');
        const pending=[equation];
        for (let i=0;i<pending.length;i++){
          const item=itemAt(pending, i);
          if (item.name.namespaceUri!==math && item.name.namespaceUri!==drawing ||
              item.name.namespaceUri===math && (['cGp','cGpRule','cSp','rSp','rSpRule','mcJc'].includes(item.name.localName) ||
                  local(item)==='r' && !one(item,math,'t')))
            throw new Error('Invalid chart math element');
          for (const child of elements(item)) pending.push(child);
        }
        parts.push({ast:parseOfficeMathElement(equation)});
        formula=true;
      }
    }
    if (formula) result.push(parts);
  }
  return result;
}

function matchShape(member:Element,namespace:string,view:Projection,depth=0) {
  const {drawing,shapes}=family(namespace),kind=local(member);
  if (!kind) throw new Error('Missing DOCX chart object kind');
  const spec=objectKinds.get(kind);
  if(!spec||depth>128||member.name.namespaceUri!==shapes)
    throw new Error('Unexpected DOCX chart drawing child');
  const [props,...body]=elements(member);
  if(!props||props.name.namespaceUri!==shapes||local(props)!==objects.get(kind))
    throw new Error('Invalid DOCX chart drawing properties');
  const [descriptor,nonVisual,...rest]=elements(props);
  if(!descriptor||!nonVisual||rest.length||descriptor.name.namespaceUri!==shapes||
    nonVisual.name.namespaceUri!==shapes||local(descriptor)!=='cNvPr'||local(nonVisual)!==spec.nonVisual)
    throw new Error('Invalid DOCX chart drawing non-visual properties');
  let index=0;
  for(const pattern of spec.contents){
    const optional=pattern.endsWith('?'),name=pattern.replace(/\?$/u,'');
    const current=body[index];
    if(current&&local(current)===name.replace(/^a:/u,'')&&current.name.namespaceUri===(name.startsWith('a:')?drawing:shapes)){
      if(name==='a:graphic'&&(!one(current,drawing,'graphicData')||elements(current).length!==1))
        throw new Error('Invalid DOCX chart graphic data');
      index++;
    }else if(!optional)throw new Error('Missing DOCX chart drawing '+name);
  }
  const content:Content[]=[];
  if(kind==='grpSp'){
    for(const child of body.slice(index)){
      if (child.name.namespaceUri===contentNamespace && local(child)==='contentPart')
        content.push(chartContent(child,member,namespace,view));
      else matchShape(child,namespace,view,depth+1);
    }
  }else if(index!==body.length)throw new Error('Unexpected DOCX chart drawing content');
  const id=attr(descriptor,'id'),name=attr(descriptor,'name');
  if(!id||!/^\+?\d+$/u.test(id.trim())||Number(id)>4294967295||name===undefined)
    throw new Error('Invalid DOCX chart drawing identity');
  const data=kind==='grpSp'?{childCount:body.length-index}:{
    published:flag(member,'fPublished',false),
    ...(kind==='sp'?{locksText:flag(member,'fLocksText',true),textLink:attr(member,'textlink')}:{}),
    ...(kind==='pic'||attr(member,'macro')!==undefined?{macro:attr(member,'macro')??''}:{}),
  };
  const table=kind==='graphicFrame'?tableModel(view.native(member),drawing):undefined;
  const equations=kind==='sp'?chartEquations(one(member,shapes,'txBody'),drawing):[];
  const locks=one(nonVisual,drawing,'grpSpLocks');
  if (locks && flag(locks,'noSelect',false)) for(const c of content)c.value.locked=true;
  return {descriptor:view.native(descriptor),table,content,info:{id,name,kind,...data,
    ...(equations.length?{equations}:{}),...(content.length?{contentParts:content.map(c=>c.value)}:{}),
    ...(table?{table:tableSummary(table,drawing)}:{})}};
}
function point(marker:Element|undefined,namespace:string) {
  const axes=elements(marker);
  if(axes.length!==2||local(axes[0])!=='x'||local(axes[1])!=='y')return;
  const value=(key:string) => {
    const children=one(marker,namespace,key)?.children;
    const first=children?.[0];
    const lexical=first?.kind==='text' && children?.length===1 ? first.value.trim() : '';
    return /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(lexical) ? Number(lexical) : NaN;
  };
  const x=value('x'),y=value('y');
  if (x>=0 && x<=1 && y>=0 && y<=1) return {x,y};
  return undefined;
}

function parts(root:Element,namespace:string,resolve?:ResolveInk) {
  if (root?.name.namespaceUri!==namespace || local(root)!=='userShapes') throw new Error('Wrong DOCX chart drawing root');
  if (getOoxmlAttribute(root,family(namespace).relations,"id")!==undefined) throw new Error("Invalid chart drawing root reference");
  const stride=family(namespace).shapes;
  const selection=drawingProjection(root,namespace,resolve);
  return elements(selection.root).map(anchor=>{
    if (anchor.name.namespaceUri!==stride || !['relSizeAnchor','absSizeAnchor'].includes(anchor.name.localName))
      throw new Error('Unknown DOCX chart drawing anchor');
    const [start,end,member,...remainder]=elements(anchor);
    const relative=local(anchor)==='relSizeAnchor';
    if(!start||!end||!member||remainder.length||start.name.namespaceUri!==stride||end.name.namespaceUri!==stride||
        local(start)!=='from'||local(end)!==(relative?'to':'ext'))
      throw new Error('Invalid DOCX chart drawing anchor contents');
    const from=point(start,stride),to=relative?point(end,stride):undefined;
    const extent=(name:string)=>{
      const v=attr(end,name)?.trim();
      return v&&/^\+?\d+$/u.test(v)&&Number(v)<=27273042316900 ? Number(v) : NaN;
    };
    // The positive coordinate type includes zero. A collapsed extent is a
    // valid saved state and must survive a name-only edit unchanged.
    const width=extent('cx'),height=extent('cy');
    if(!from||(relative?!to:!(width>=0&&height>=0)||elements(end).length>0))
      throw new Error('Invalid DOCX chart drawing marker');
    const {descriptor,info:properties,table,content}=matchShape(member,namespace,selection.view);
    const info={...properties,from,...(relative?{to}:{extentEmu:{width,height}})};
    return {info,descriptor,anchor:selection.view.native(anchor),table,content};
  });
}

export function chartDrawingMembers(root:Element,namespace:string,resolve?:ResolveInk) {
  return parts(root,namespace,resolve).map(m=>m.info);
}

export type Change={id:string;expectedName:string;removeContent?:ContentIdentity;table?:TableChange;name?:string;position?:{x:number;y:number}};
export function editChartDrawing(root:Element,namespace:string,change:Change) {
  const matches=parts(root,namespace).filter(m=>m.info.id===change?.id);
  const match=matches[0];
  if (!match || matches.length!==1 || match.info.name!==change.expectedName)
    throw new Error('A unique current chart drawing member is required');
  const {info,descriptor,anchor}=match;
  if (change.removeContent!==undefined){
    const request=change.removeContent;
    const matches=match.content.filter(c=>c.value.id===request?.id);
    const current=matches[0];
    if (!current || matches.length!==1 || current.value.locked || current.value.name!==request.name ||
        current.value.relationshipId!==request.relationshipId || Object.keys(change).some(key=>!['id','expectedName','removeContent'].includes(key)))
      throw new Error('请单独选择一个可编辑的图表墨迹');
    current.parent.children.splice(current.parent.children.indexOf(current.node),1);
    return;
  }
  if (change.table!==undefined) {
    if (!match.table || Object.keys(change).some(k=>!['id','expectedName','table'].includes(k)))
      throw new Error('Select a single unmerged table with unique row and column identifiers');
    editTable(match.table,family(namespace).drawing,change.table);
    return;
  }
  if (change.name===undefined && !change.position) throw new Error('Specify a chart member name or position');
  if (change.name!==undefined && (typeof change.name!=='string' || !change.name.trim() || change.name.length>255 ||
      /[\u0000-\u001f\ufffe\uffff]/u.test(change.name))) throw new TypeError('Invalid chart drawing name');
  if (change.position) {
    const {x,y}=change.position;
    const markers=[{tag:'from',x,y}];
    if ('to' in info && info.to) markers.push({tag:'to',x:x+(info.to.x-info.from.x),y:y+(info.to.y-info.from.y)});
    if (!markers.every(m=>[m.x,m.y].every(p=>Number.isFinite(p) && p>=0 && p<=1)))
      throw new RangeError('Chart drawing must remain inside the chart');
    const stride=family(namespace).shapes;
    for(const {tag,x,y} of markers) {
      const marker=one(anchor,stride,tag);
      for(const [key,value] of [['x',x],['y',y]] as const) {
        const target=one(marker,stride,key);
        if (!target) throw new Error('Missing DOCX chart position');
        target.children=[{kind:'text',value:String(value)}];
      }
    }
  }
  if(change.name!==undefined) setOoxmlAttribute(descriptor,ooxmlName('','name',''),change.name);
}
