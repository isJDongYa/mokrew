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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import {pdfTableGrids} from './pdfTableGeometry.js';

type Element=import('../pdfTypes.js').PdfStructureElementSnapshot;
type Layout=Partial<import('../pdfTypes.js').PdfLogicalStructureSnapshot>;
type Rect=readonly number[];
type Item={text:string;x:number;y:number;width:number;height:number;structureElementId?:string};
type Field=import('../pdfTypes.js').PdfFormFieldSnapshot;
type Block={id:string;text:string;parts:{rect:Rect;selection?:{nodeId?:unknown};nativeSources?:{selection?:{nodeId?:unknown}}[]}[]};
type Link={table:string;headers:string[];role:string;rowIndex:number;columnIndex:number;rowSpan:number;columnSpan:number};
const role=(e:Element)=>e.effectiveRole?.role??e.type??'';
const unique=(values:string[])=>[...new Set(values)];
const rowId=(r:number,c:number)=>r*128+c;

function attributes(layout:Layout,element:Element) {
  if(element.effectiveAttributes) return element.effectiveAttributes.find(attr=>attr.owner==='Table')?.values??{};
  const inherited=(element.classes??[]).flatMap(name=>layout.classMap?.find(c=>c.className===name)?.attributes??[]);
  const merged: Record<string,unknown>={};
  for(const entry of [...inherited,...element.attributes??[]]) {
    if(entry.owner==='Table' && entry.values)Object.assign(merged,entry.values);
  }
  return merged;
}
function describe(text:string) {
  const raw=text.trim();
  if(!text) return {kind:'missing'};
  if(!raw) return {kind:'whitespace'};
  if(/^\d+$/u.test(raw) && (/^0\d/u.test(raw)||raw.length>15)) return {kind:'identifier',reason:'leading-zero-or-long-digits'};
  if(/^\d{1,4}[-/]\d{1,2}[-/]\d{1,4}$/u.test(raw)) return {kind:'date-candidate',reason:'unresolved-locale'};
  const amount=/^([($¥￥€£]?)(-?\d+(?:\.\d+)?)(\)|%|\s*\p{L}+)?$/u.exec(raw);
  if(!amount?.[2] || (amount[1]==='(')!==(amount[3]===')') || amount[2].replace(/\D/gu,'').length>15) return {kind:'text'};
  return {kind:'number-candidate',decimal:(amount[1]==='(' ? '-':'')+amount[2],
    unit:amount[1]==='(' ? undefined : (amount[1]||amount[3]?.trim()),reason:'display-format'};
}

function extent(boxes:Rect[]) {
  if(!boxes.length) return;
  return boxes.reduce<[number,number,number,number]>((result,box)=>[
    Math.min(result[0],itemAt(box, 0)),Math.min(result[1],itemAt(box, 1)),
    Math.max(result[2],itemAt(box, 2)),Math.max(result[3],itemAt(box, 3)),
  ],[Infinity,Infinity,-Infinity,-Infinity]);
}

export function tableCells<T extends Item,B extends Block>(layout:Layout,fields:Field[],page:number,pageId:string,
    renderOps:unknown,runs:T[],tagged:B[],flow:(members:T[])=>{text:string;parts:{rect:Rect}[]},
    transform:(box:unknown)=>Rect,readOnly=false) {
  const cells:(Link & Block & {rect?:Rect;[key:string]:unknown})[]=[];
  const diagnostics:{code:string;id:string;[detail:string]:unknown}[]=[];
  const issue=(code:string,id:string,detail?:Record<string,unknown>)=>diagnostics.push({code,id,...detail});
  const children=new Map<string,Element[]>(),parents=new Map<string,Element>();
  const anchors=new Map<string,string|null>(),content=new Map(tagged.map(b=>[b.id,b]));
  for(const e of layout.elements??[]) {
    if(parents.has(e.id)) issue('repeated-element',e.id);
    parents.set(e.id,e);
    if(e.structureId) {
      if(anchors.has(e.structureId)){
        issue('duplicate-id',e.id,{structureId:e.structureId,prior:anchors.get(e.structureId)});
        anchors.set(e.structureId,null);
      } else anchors.set(e.structureId,e.id);
    }
    if(e.treeParentId) {
      const siblings=children.get(e.treeParentId)??[];
      siblings.push(e);
      children.set(e.treeParentId,siblings);
    }
  }
  const byParent=(element:Element)=>children.get(element.id)??[];
  function ancestor(element:Element,roles:string[]) {
    let e=parents.get(element.treeParentId??'');
    for(let depth=0;e && depth<80;depth++,e=parents.get(e.treeParentId??'')) if(roles.includes(role(e)))return e;
    return undefined;
  }
  for(const element of parents.values()) {
    if(!['Table','THead','TBody','TFoot','TR','TD','TH'].includes(role(element)))continue;
    const parent=parents.get(element.treeParentId??'');
    if(parent?.ref && parent.ref!==element.parentRef)issue('wrong-parent',element.id,
      {actual:element.parentRef,expected:parent.ref});
    const seen=new Set<string>();
    for(const child of element.kids??[]) if(child.kind==='element'&&child.ref) {
      if(seen.has(child.ref)) issue('repeated-child',element.id,{ref:child.ref});
      seen.add(child.ref);
    }
    if(role(element)==='TR') for(const child of byParent(element)){
      if(!['TD','TH'].includes(role(child)))issue('invalid-cell-role',child.id,{row:element.id,actual:role(child)});
    }
  }
  const groups=(element:Element)=>['THead','TBody','TFoot'].includes(role(element));
  const pageRef=pageId.replace(/^pdf:page:/u,'');
  for(const table of (layout.elements??[]).filter(e=>role(e)==='Table')) {
    const rows=byParent(table).flatMap<{row:Element;section?:string}>(e=>groups(e)?byParent(e).map(row=>({row,section:role(e)})):[{row:e}])
      .filter(({row})=>role(row)==='TR');
    const container=ancestor(table,['TH','TD']);
    const nesting=container?{parentCell:container.id,parentTable:ancestor(container,['Table'])?.id}:{};
    if(!rows.length) issue('missing-rows',table.id);
    const occupied=new Set<number>();
    const headings:{cell:Link;id:string;scope:unknown}[]=[];
    let width=0,relevant=false;
    if(rows.length>500) {issue('table-size-limit',table.id);continue}
    for(const [r,{row,section}] of rows.entries()) {
      let c=0;
      for(const element of byParent(row).filter(e=>['TD','TH'].includes(role(e)))) {
        const attrs=attributes(layout,element);
        const positive=(key:string)=>{
          const value=attrs[key]??1;
          if(typeof value==='number'&&Number.isSafeInteger(value)&&value>0&&value<=128) return value;
          issue('invalid-'+key,element.id);
          return 1;
        };
        const rowSpan=positive('RowSpan'),columnSpan=positive('ColSpan');
        if(r+rowSpan>rows.length) issue('row-span-overflow',element.id);
        while(c<128&&occupied.has(rowId(r,c))) c++;
        if(c+columnSpan>128) {issue('column-overflow',element.id);break}
        for(let y=r;y<Math.min(rows.length,r+rowSpan);y++) for(let x=c;x<c+columnSpan;x++) {
          if(occupied.has(rowId(y,x))) issue('overlap',element.id);
          occupied.add(rowId(y,x));
        }
        const group=content.get(element.id);
        const direct=isList(attrs.Headers)?attrs.Headers.filter((v):v is string=>typeof v==='string'):[];
        const referenced:string[]=[];
        if(attrs.Headers!==undefined && (!isList(attrs.Headers)||direct.length!==attrs.Headers.length))
          issue('invalid-headers',element.id,{raw:attrs.Headers});
        for(const id of direct){
          const target=anchors.get(id),header=target?parents.get(target):undefined;
          if(!header) issue(target===null?'ambiguous-header':'missing-header',element.id,{header:id});
          else if(role(header)!=='TH' || ancestor(header,['Table'])!==table || header===element)
            issue('invalid-header-target',element.id,{header:id,target});
          else if(referenced.includes(header.id)) issue('repeated-header',element.id,{header:id});
          else referenced.push(header.id);
        }
        const inferred=headings.filter(({cell,scope})=>
          (scope!=='Row' && cell.rowIndex<r+1 && cell.columnIndex<=c+1 && c+1<cell.columnIndex+cell.columnSpan) ||
          ((scope==='Row'||scope==='Both') && cell.rowIndex===r+1 && cell.columnIndex<c+1)).map(e=>e.id);
        const link={table:table.id,rowIndex:r+1,columnIndex:c+1,rowSpan,columnSpan,role:role(element),
          headers:unique(direct.length?referenced:inferred)};
        if(link.role==='TH') headings.push({cell:link,id:element.id,scope:attrs.Scope});
        if(group || (element.pageRef??row.pageRef??table.pageRef)===pageRef) {
          relevant=true;
          const text=element.actualText??group?.text??'';
          const parts=group?.parts??[];
          cells.push({...group,...link,...nesting,id:element.id,row:row.id,section,attributes:attrs,
            text,parts,...optionalField('rect', extent(parts.map(p=>p.rect))),dataType:describe(text),readOnly:true,
            evidence:'structure',confidence:'authored',headerSource:direct.length?'Headers':'position'});
        }
        c+=columnSpan;
        width=Math.max(width,c);
      }
    }
    if(relevant) for(const [index,{row}] of rows.entries()) {
      for(let col=0;col<width;col++) if(!occupied.has(rowId(index,col))) {issue('missing-cell',row.id);break}
    }
  }
  const taggedText=(item:T)=>{
    let e=parents.get(item.structureElementId??'');
    for(let depth=0;e&&depth<80;depth++,e=parents.get(e.treeParentId??'')) if(['TD','TH'].includes(role(e))) return true;
    return false;
  };
  // Geometry supplements authored tags only when the entire grid maps to
  // the same logical cells. Never infer a second table over authored content.
  if(cells.length){
    const byId=new Map(cells.map(c=>[c.id,c]));
    for(const grid of pdfTableGrids({renderOps},runs)){
      if(!['ruled','filled'].includes(grid.evidence)||grid.uncertain.length)continue;
      const matches=grid.cells.flatMap((row,r)=>row.map((members,c)=>{
        const sources=members.map(m=>{
          const e=parents.get(m.structureElementId??'');
          return e && (['TH','TD'].includes(role(e))?e:ancestor(e,['TH','TD']));
        });
        const first=sources[0];
        if(!first||!sources.every(e=>e===first))return;
        const cell=byId.get(first.id);
        if(!cell||cell.rowIndex!==r+1||cell.columnIndex!==c+1||cell.rowSpan!==1||cell.columnSpan!==1)return;
        return {cell,rect:[itemAt(grid.xs, c),itemAt(grid.ys, r+1),itemAt(grid.xs, c+1),itemAt(grid.ys, r)]};
      }));
      const table=matches[0]?.cell.table;
      if(!table || !matches.every(m=>m?.cell.table===table) || cells.filter(c=>c.table===table).length!==matches.length)continue;
      for(const match of matches) if(match) Object.assign(match.cell,{
        textRect:match.cell.rect,rect:match.rect,geometrySource:grid.evidence});
    }
  }
  const grids=pdfTableGrids({renderOps},runs.filter(r=>!taggedText(r)));
  for(const [i,grid] of grids.entries()) {
    const table=pageId+'/table/'+i;
    for(const item of grid.uncertain) issue('crosses-cell-boundary',table+'/'+item.x+'/'+item.y,
      {table,confidence:'review',reason:'no-safe-glyph-boundary',...flow([item])});
    const title=runs.filter(run=>run.y>itemAt(grid.ys, 0) && run.y<itemAt(grid.ys, 0)+110).sort((a,b)=>a.y-b.y)[0]?.text;
    for(const [r,row] of grid.cells.entries()) for(const [c,members] of row.entries()) {
      const id=table+'/'+(r+1)+'/'+(c+1);
      const rect=[itemAt(grid.xs, c),itemAt(grid.ys, r+1),itemAt(grid.xs, c+1),itemAt(grid.ys, r)];
      const sorted=[...members].sort((a,b)=>Math.abs(a.y-b.y)<.5?a.x-b.x:b.y-a.y);
      const lines:T[][]=[];
      for(const run of sorted) {
        const last=lines.at(-1);
        if(last && Math.abs(itemAt(last,0).y-run.y)<run.height*.5) last.push(run);
        else lines.push([run]);
      }
      const fragments=lines.map(flow);
      const text=fragments.map(row=>row.text).join('\n');
      cells.push({table,title,id,row:table+'/'+(r+1),rowIndex:r+1,columnIndex:c+1,rowSpan:1,columnSpan:1,
        text,parts:fragments.flatMap(fragment=>fragment.parts),rect,role:r===0?'TH':'TD',
        headers:r===0?[]:[table+'/1/'+(c+1)],headerSource:'inferred',dataType:describe(text),
        readOnly:true,confidence:grid.uncertain.length?'review':'inferred',evidence:grid.evidence});
    }
  }
  const widgets=fields.flatMap(field=>(field.widgets??[]).filter(w=>w.pageNumber===page).map(widget=>{
    const signature=field.type==='Sig';
    const locked=readOnly || !!((field.flags??0)&1) || !!((widget.flags??0)&(2|32|64))
      || field.type==='Tx' && !!((field.flags??0)&8192);
    const action=locked ? 'read-only' : signature ? field.value ? 'read-only':'sign' :
      ['Tx','Ch','Btn'].includes(field.type ?? '')?'setFormFieldValue':'read-only';
    return {id:widget.id,fieldId:field.id,name:field.name,type:field.type,rect:transform(widget.rect),
      role:signature?'signature':'form-field',action};
  }));
  for(const cell of cells) {
    const box=cell.rect;
    if(!box) continue;
    cell.paperRole=!cell.text.trim()?'blank':/^[_＿]+$/u.test(cell.text.trim())?'placeholder':'printed-text';
    cell.widgets=widgets.filter(({rect})=>itemAt(rect, 0)<itemAt(box, 2) && itemAt(rect, 2)>itemAt(box, 0) && itemAt(rect, 1)<itemAt(box, 3) && itemAt(rect, 3)>itemAt(box, 1));
  }
  return {cells,diagnostics};
}

// Preserve physical cell coordinates. A continuation is only a reading link.
// Similar column widths alone cannot join unrelated invoices.
export function tableSequence() {
  type Previous={page:number;table:string;first:string;title:string;headings:string[];starts:number[];rows:number};
  let prior:Previous[]=[];
  return (page:number,cells:ReturnType<typeof tableCells>['cells'])=>{
    const current:Previous[]=[];
    const grouped=new Map<string,typeof cells>();
    for(const cell of cells) {
      const group=grouped.get(cell.table)??[];
      group.push(cell);
      grouped.set(cell.table,group);
    }
    for(const [table,entries] of grouped) {
      const head=entries.filter(entry=>entry.role==='TH'&&entry.rowIndex===1);
      const headings=head.map(h=>h.text.trim());
      const starts=head.map(h=>Number(h.parts[0]?.rect[0]));
      const caption=String(head[0]?.title??'').trim();
      const title=caption.replace(/\s*(?:\(?continued\)?|[（(]?续表?[）)]?)$/iu,'').trim();
      const matches=title && caption!==title && head.length>1 ? prior.filter(candidate=>
        candidate.page===page-1 && candidate.title===title && candidate.headings.length===headings.length &&
        headings.every((heading,i)=>heading===candidate.headings[i] && Math.abs(itemAt(starts, i)-itemAt(candidate.starts, i))<=2)) : [];
      const parent=matches.length===1 ? matches[0] : undefined;
      const first=parent?.first??table;
      let rows=0;
      for(const cell of entries) {
        const repeated=parent!==undefined && cell.rowIndex===1 && cell.role==='TH';
        const logicalRowIndex=repeated ? 1:(parent ? parent.rows+cell.rowIndex-1:cell.rowIndex);
        Object.assign(cell,{logicalTable:first,logicalRowIndex,repeatedHeader:repeated,
          ...(parent?{continuedFrom:{page:parent.page,table:parent.table,reason:'caption-headers-and-positions'}}:{})});
        rows=Math.max(rows,logicalRowIndex+cell.rowSpan-1);
      }
      current.push({page,table,first,title,headings,starts,rows});
    }
    prior=current;
  };
}
