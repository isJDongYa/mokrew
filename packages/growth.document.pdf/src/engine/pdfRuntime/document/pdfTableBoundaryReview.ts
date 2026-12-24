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
import { reader, shape, text, finite, optional, list, choice, isObject } from '@mokrew/contracts/response-checks';
import { itemAt, isList, numbers } from '@mokrew/contracts/field-values';
import { isBox } from '@mokrew/contracts/pdf-values';
import { isPdfCommand } from '../editing/pdfCommandInputs.js';
import { readPdfSemanticAst } from './pdfSemanticAst.js';

type Ast=Parameters<typeof readPdfSemanticAst>[0];
type Options=Parameters<typeof readPdfSemanticAst>[2];
type Rect=[number,number,number,number];
type Part={text:string;source:string;rect:Rect;editTarget?:{nodeId?:string}};
type Cell={
  id:string;table:string;text:string;rowIndex:number;columnIndex:number;rowSpan:number;columnSpan:number;
  role:string;confidence:string;evidence:string;geometrySource?:string;parts:Part[];widgets?:unknown[];rect?:Rect;
};
type Obstacle={type:string;reason?:string;rect:Rect;occurrenceId?:string;item?:{
  fill?:string;clips?:unknown[];stroke?:unknown;points?:number[];matrix?:number[];source?:{paintOrder?:number;nodeId?:string;formPath?:unknown};
}};
const readCell=reader(shape({
  id:text,table:text,text,rowIndex:finite,columnIndex:finite,rowSpan:finite,columnSpan:finite,
  role:text,confidence:text,evidence:text,geometrySource:optional(text),widgets:optional(isList),rect:optional(isBox),
  parts:list(shape({text,source:text,rect:isBox,editTarget:optional(shape({nodeId:optional(text)}))})),
}),'PDF 表格单元格');
// Only rendered paths can be candidate cell backgrounds.
const isPath=shape({
  type:choice('path'),rect:isBox,occurrenceId:text,
  item:shape({fill:optional(text),clips:isList,stroke:optional(isObject),points:numbers,matrix:numbers,
    source:shape({paintOrder:optional(finite),nodeId:optional(text),formPath:optional(isObject)})}),
});
const box=(r:unknown):r is Rect=>isBox(r)&&r[0]<r[2]&&r[1]<r[3];
const contains=(outer:Rect,inner:Rect)=>outer[0]<inner[0]&&outer[1]<inner[1]&&outer[2]>inner[2]&&outer[3]>inner[3];

// Only a plain axis-aligned filled rectangle containing this one text cell
// qualifies as a cell background. Other paths remain write obstacles.
function background(o:Obstacle){
  const p=o.item?.points,m=o.item?.matrix;
  if(o.type!=='path'||!o.item?.fill||o.item.stroke||o.item.clips?.length||!o.occurrenceId||
    !m||m.length!==6||m[1]!==0||m[2]!==0||!p||p.length!==13||!box(o.rect))return false;
  return p[0]===0&&p[3]===1&&p[6]===1&&p[9]===1&&p[12]===3&&
    p[1]===p[10]&&p[2]===p[5]&&p[4]===p[7]&&p[8]===p[11];
}

function describeTable(id:string, group:Cell[], objects:Obstacle[],locked:boolean) {
  const columns=Math.max(...group.map(cell=>cell.columnIndex+cell.columnSpan-1));
  const rows=Math.max(...group.map(cell=>cell.rowIndex+cell.rowSpan-1));
  if(columns<1||rows<1||columns>128||rows>500)return;
  const candidates=group.map(cell=>{
    const source=cell.rect;
    const fill=source&&cell.evidence==='structure'&&!cell.geometrySource
      ? objects.filter(o=>background(o)&&contains(o.rect,source)&&!group.some(other=>
          other!==cell&&other.rect&&contains(o.rect,other.rect))) : [];
    const backing=fill.length===1?fill[0]:undefined;
    const precise=!!backing||!!cell.geometrySource||cell.evidence==='ruled'||cell.evidence==='filled';
    const origin=backing?.item?.source;
    const target=origin?.nodeId&&!origin.formPath&&!cell.widgets?.length?origin:undefined;
    return {cell,frame:backing?.rect??source,backing:backing?.occurrenceId,precise,target};
  });
  function edges(count:number,vertical:boolean){
    const values: number[]=[];
    for(let i=0;i<=count;i++){
      const left:number[]=[],right:number[]=[];
      for(const {cell,frame,precise} of candidates){
        if(!box(frame))continue;
        const start=(vertical?cell.columnIndex:cell.rowIndex)-1;
        const end=start+(vertical?cell.columnSpan:cell.rowSpan);
        const low=vertical?frame[0]:-frame[3],high=vertical?frame[2]:-frame[1];
        if(start===i)right.push(low-(i===0&&!precise?5:0));
        if(end===i)left.push(high+(i===count&&!precise?5:0));
      }
      if(!left.length&&!right.length)return [];
      const pos=!left.length?Math.min(...right):!right.length?Math.max(...left):(Math.min(...right)+Math.max(...left))/2;
      if(!Number.isFinite(pos))return [];
      values.push(vertical?pos:-pos);
    }
    return values;
  }
  const xs=edges(columns,true),ys=edges(rows,false);
  if(xs.length!==columns+1||ys.length!==rows+1||xs.some((x,i)=>i&&x<=itemAt(xs, i-1))||ys.some((y,i)=>i&&y>=itemAt(ys, i-1)))return;
  const cells=candidates.map(({cell,frame,backing,precise,target})=>{
    const part=cell.parts[0],r=cell.rowIndex-1,c=cell.columnIndex-1;
    const rect:Rect=[itemAt(xs, c),itemAt(ys, r+cell.rowSpan),itemAt(xs, c+cell.columnSpan),itemAt(ys, r)];
    const valid=cell.parts.every(p=>box(p.rect)&&contains(rect,p.rect));
    const editable=!locked&&valid&&cell.role==='TD'&&cell.rowSpan===1&&cell.columnSpan===1
      &&['authored','inferred'].includes(cell.confidence)&&!cell.widgets?.length&&cell.parts.length===1
      &&part?.source==='native'&&!!part.editTarget?.nodeId&&part.text===cell.text;
    return {id:cell.id,text:cell.text,row:cell.rowIndex,column:cell.columnIndex,rowSpan:cell.rowSpan,columnSpan:cell.columnSpan,
      role:cell.role,editable,rect,frame:precise?frame:undefined,backing,target,
      confidence:!valid?'conflict':precise?'geometry':'inferred',parts:cell.parts.map(p=>p.rect)};
  });
  const resizable=!locked&&columns>1&&cells.every(c=>c.target&&c.frame&&c.confidence==='geometry')
    &&new Set(cells.map(c=>c.backing)).size===cells.length;
  return {id,rows,columns,xs,ys,cells,resizable,estimated:cells.some(c=>c.confidence!=='geometry')};
}

export function pdfTableBoundaryReview(ast:Ast,page:unknown,options:Options){
  if(typeof page!=='number'||!Number.isSafeInteger(page)||page<1||page>ast.pages.length)
    throw new Error('请选择要复核的 PDF 表格页。');
  const { exportText: _exportText, ...review } = options;
  const read=(scope:string)=>{
    const result=readPdfSemanticAst(ast,{scope,page,limit:100},{...review,tableExport:false});
    if(!('items' in result)||!result.complete||result.errors?.length||result.unreadable?.length)
      throw new Error('当前表格或相邻对象未读完，无法完整核对边界。');
    return result;
  };
  const table=read('tables'),objects=read('objects').items.filter(isPath);
  const groups=new Map<string,Cell[]>();
  for(const item of table.items){
    const cell=readCell(item);
    const rows=groups.get(cell.table) ?? [];
    rows.push(cell);
    groups.set(cell.table,rows);
  }
  const warnings=(table.tableWarnings??[]).map(row=>String((row).code));
  const tables: NonNullable<ReturnType<typeof describeTable>>[]=[];
  for(const [id,cells] of groups) {
    const described=describeTable(id,cells,objects,!!options.readOnly||!!warnings.length);
    if(described)tables.push(described);
    else warnings.push('ambiguous-grid');
  }
  return {page,documentId:ast.documentId,revision:ast.revision,tables,warnings};
}

function edgeAt(columns: readonly number[], index: number): number {
  const edge=columns[index];
  if(edge===undefined)throw new Error('推断列线无效或相交。');
  return edge;
}

function separated(columns: readonly number[]): boolean {
  let previous: number | undefined;
  for(const edge of columns){
    if(previous!==undefined&&edge-previous<1)return false;
    previous=edge;
  }
  return true;
}

export function planPdfTableColumns(review:ReturnType<typeof pdfTableBoundaryReview>,request:Record<string,unknown>){
  const table=review.tables.find(t=>t.id===request.tableId);
  const edges=request.columnEdges;
  if(!table?.resizable||review.warnings.length||!numbers(edges)||edges.length!==table.xs.length
      ||edges[0]!==table.xs[0]||edges.at(-1)!==table.xs.at(-1)
      ||!separated(edges))
    throw new Error('只能调整具有独立原生色块的标记表格内部列宽。');
  const commands: import('../pdfTypes.js').Pdf2DocumentEditCommand[]=[];
  for(const cell of table.cells){
    const i=cell.column-1,j=i+cell.columnSpan;
    const dx=edgeAt(edges,i)-edgeAt(table.xs,i),dr=edgeAt(edges,j)-edgeAt(table.xs,j);
    if(!dx&&!dr)continue;
    if(!cell.frame)throw new Error('请重新选择并确认当前单元格及推断边界。');
    const [x,y,r,top]=cell.frame;
    const moved:Rect=[x+dx,y,r+dr,top];
    if(moved[2]-moved[0]<1||cell.parts.some(part=>!box(part)||!contains(moved,part)))
      throw new Error('第 '+cell.row+' 行第 '+cell.column+' 列无法容纳原文字，请放宽边界。');
    // Shift only the frame edges. Preserve the gutter, text, and MCID associations.
    const factor=(moved[2]-moved[0])/(r-x);
    const command={kind:'pdf.transformVectorShape',target:cell.target,pageNumber:review.page,
      pageTransform:[factor,0,0,1,moved[0]-factor*x,0]};
    if(!isPdfCommand(command)) throw new Error('无法定位表格的原生色块。');
    commands.push(command);
  }
  if(!commands.length)throw new Error('请先移动一条列线。');
  return {kind:'document.batch' as const,commands};
}

export function approvedPdfTableBounds(review:ReturnType<typeof pdfTableBoundaryReview>,
    request:Record<string,unknown>){
  const table=review.tables.find(t=>t.id===request.tableId);
  const cell=table?.cells.find(c=>c.id===request.cellId);
  const xs=request.columnEdges;
  if(!table||!cell?.editable||cell.row!==request.tableRow||cell.column!==request.tableColumn||
    request.confirmBoundaries!==true||!isList(xs)||xs.length!==table.xs.length||
    xs[0]!==table.xs[0]||xs.at(-1)!==table.xs.at(-1))throw new Error('请重新选择并确认当前单元格及推断边界。');
  if(!numbers(xs)||!separated(xs))throw new Error('推断列线无效或相交。');
  const edges=(item:typeof cell):Rect=>[edgeAt(xs,item.column-1),item.rect[1],edgeAt(xs,item.column+item.columnSpan-1),item.rect[3]];
  for(const other of table.cells){
    const candidate=edges(other);
    if(other.parts.some(p=>!box(p)||!contains(candidate,p)))throw new Error('调整后的列线跨越文字，请恢复或移动边界。');
  }
  const rect=edges(cell);
  if(cell.frame){
    rect[0]=Math.max(rect[0],cell.frame[0]);rect[2]=Math.min(rect[2],cell.frame[2]);
    rect[1]=Math.max(rect[1],cell.frame[1]);rect[3]=Math.min(rect[3],cell.frame[3]);
  }
  return {rect,backing:cell.backing,cellId:cell.id};
}
