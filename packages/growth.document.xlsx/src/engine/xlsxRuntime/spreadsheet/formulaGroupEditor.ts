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
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  XlsxWorksheetCellModel, XlsxWorksheetModel, XlsxSharedFormulaFollowerModel, XlsxSharedFormulaMasterModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement, XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { groupedFormulas } from '../ast/gridIndex.js';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import {translateXlsxFormulaA1References} from './formulaReferences.js';
import {firstOoxmlElement,getOoxmlAttribute,ooxmlElement,ooxmlName,setOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {formatXlsxCellReference,parseXlsxCellRangeReference,parseXlsxCellReference} from './cellReference.js';
import {parseXlsxFormula} from './formulaLanguage.js';
import {inspectXlsxPackage} from './package.js';
import {invalidateXlsxCalculationChain} from './calculationChain.js';
import { requireSheetData,resolveXlsxCells,resolveXlsxRows,updateXlsxWorksheetDimension,ensureXlsxCell,ensureXlsxRow,
  pruneEmptyCell} from './worksheetGridXml.js';

type Bounds=Pick<XlsxCellRangeReference,'start'|'end'>;
type FormulaCell=import('./calculationTypes.js').CalculationCell;
type FormulaSheet={cells:readonly FormulaCell[]} & Pick<XlsxWorksheetModel,'mergedRanges'|'protection'|'partPath'> & {opaqueSource?:boolean};
type FormulaSource={worksheets:ReadonlyMap<string,FormulaSheet>};
type FormulaTarget={sheet:string;cell:string;clear?:boolean};
type ArrayWrite={kind?:string;sheet?:string;sheetId?:string;cell?:string;startCell?:string;
  values?:readonly (readonly unknown[])[]; formula?:{kind:string;range?:string}};
type SharedCell=XlsxWorksheetCellModel & {formula:XlsxSharedFormulaMasterModel|XlsxSharedFormulaFollowerModel};
type FormulaPatch=(node:OoxmlXmlElement|undefined)=>void;
const overlaps=(left: Bounds,right: Bounds)=>left.start.row<=right.end.row&&left.end.row>=right.start.row
  && left.start.column<=right.end.column&&left.end.column>=right.start.column;
const contains=(range: Bounds,cell: XlsxCellReference)=>cell.row>=range.start.row&&cell.row<=range.end.row
  && cell.column>=range.start.column&&cell.column<=range.end.column;
function hasContent(content:{kind:string}) { return content.kind!=='blank' }
function byReference(sheet: FormulaSheet,reference: string) { return sheet.cells.find((item)=>item.reference===reference); }

// A new si group has no dependency edges between its master and members.
// Schedule each member for calculation, and expose materialized formulas as
// changed nodes without treating them as direct user input for validation.
export function sharedFormulaChangeCells(before: FormulaSource,after: FormulaSource,targets: FormulaTarget[]) {
  const sheet=targets[0]?.sheet;
  if(sheet===undefined)return targets;
  if(targets.some(target=>target.sheet!==sheet)) return targets;
  const direct=new Set(targets.map(target=>target.cell));
  let result: Map<string, FormulaTarget> | undefined;
  for(const ast of [before,after]) {
    const model=ast.worksheets.get(sheet);
    if(!model) continue;
    for(const cell of groupedFormulas(model.cells)) {
      const formula=cell.formula;
      if(formula?.kind!=='shared' || formula.role!=='follower' || !formula.masterCell ||
          !direct.has(formula.masterCell) || direct.has(cell.reference)) continue;
      result??=new Map(targets.map(target=>[target.cell,target]));
      result.set(cell.reference,{sheet,cell:cell.reference});
    }
  }
  return result?[...result.values()]:targets;
}

export function assertXlsxArrayWriteRange(ast: FormulaSource & {workbook:{sheets:readonly {id:string;name:string}[]}},
  command: ArrayWrite,assertWritable: (cell:string)=>void) {
  const single = ['sheet.setCell','sheet.setTypedCell','sheet.setSharedString','sheet.setRichValue','sheet.insertCellImage','sheet.setCellCheckbox'].includes(command.kind??'');
  if (!single && command.kind!=='sheet.setRange') return;
  const key = command.sheetId ?? command.sheet;
  const metadata = ast.workbook.sheets.find(sheet=>sheet.id===key || sheet.name===key);
  const sheet = metadata && ast.worksheets.get(metadata.id);
  const reference = single ? command.cell : command.startCell;
  if (!sheet || typeof reference!=='string') return;
  const height = single ? 1 : command.values?.length;
  const width = single ? 1 : command.values?.[0]?.length;
  if (!height || !width) return;
  const start = parseXlsxCellReference(reference);
  const end = {row:start.row+height-1,column:start.column+width-1};
  const write = {start,end};
  if(command.formula && ['array','dataTable','shared'].includes(command.formula.kind)) {
    if(!command.formula.range)throw new Error('缺少公式组范围');
    const range=parseXlsxCellRangeReference(command.formula.range);
    if(sheet.protection?.sheet) {
      const count=(range.end.row-range.start.row+1)*(range.end.column-range.start.column+1);
      if(count>100_000) throw new Error('受保护工作表上的公式组过大，无法安全校验每个目标单元格。');
      for(let row=range.start.row;row<=range.end.row;row++) for(let column=range.start.column;column<=range.end.column;column++)
        assertWritable(formatXlsxCellReference({row,column}));
    }
    if(command.formula.kind!=='shared' && (
      sheet.cells.some((cell: FormulaCell)=>cell.reference!==reference && contains(range,cell) &&
        (cell.formula || cell.formulaMembership || cell.metadata || cell.content && hasContent(cell.content))) ||
      sheet.mergedRanges.some((merge)=>overlaps(range,parseXlsxCellRangeReference(merge.reference)))))
      throw Error('公式组将覆盖其他单元格的内容或合并区域。');
  }
  for (const {formula} of groupedFormulas(sheet.cells)) {
    if (formula?.kind!=='array' && formula?.kind!=='dataTable' || !overlaps(formula.range,write)) continue;
    if (contains(write,formula.range.start) && contains(write,formula.range.end)) continue;
    if (formula.kind==='dataTable') throw new Error('不能修改模拟运算表的一部分 '+formula.range.reference+'。');
    throw new Error('不能修改传统数组公式的一部分 '+formula.range.reference+'。请打开“编辑公式组”或选择整个结果区域。');
  }
}

// §18.3.1.40: a cell with no t="shared" and matching si is independent,
// even when it lies inside the master's rectangular ref. Only materialize
// actual followers when the master is overwritten or its range shrinks.
function materializeMember(node: OoxmlXmlElement | undefined,cell: FormulaCell) {
  const formula=cell.formula;
  if (formula?.kind!=='shared' || formula.role!=='follower' || !formula.masterCell || formula.masterText===undefined ||
      !node || getOoxmlAttribute(node,'','t')!=='shared' ||
      Number(getOoxmlAttribute(node,'','si'))!==formula.sharedIndex)
    throw Error('无法定位共享公式成员 '+cell.reference);
  const origin=parseXlsxCellReference(formula.masterCell);
  const text=translateXlsxFormulaA1References(formula.masterText,cell.row-origin.row,cell.column-origin.column);
  for(const key of ['t','si','ref']) setOoxmlAttribute(node,ooxmlName('',key,''),undefined);
  node.children=[{kind:'text',value:text}];
}

// Removing a follower in a linear shared group divides its editable range.
// Work on the transaction's part tree. Unrelated and two-dimensional groups
// retain their original ranges, including any pre-existing independent cells.
function splitLinearGroups(groups: readonly XlsxWorksheetCellModel[],targets: Set<string>,reserved?: number) {
  const affected=new Set<number>(),used=new Set([reserved]);
  const patches=new Map<string,FormulaPatch>();
  for(const {reference,formula} of groups){
    if(formula?.kind!=='shared')continue;
    used.add(formula.sharedIndex);
    if(formula.role==='follower' && targets.has(reference) && formula.masterCell && !targets.has(formula.masterCell))
      affected.add(formula.sharedIndex);
  }
  if(!affected.size)return patches;
  let next=0;
  const allocate=()=>{while(used.has(next))next++;return next++};
  const members=Map.groupBy(groups.filter((c):c is SharedCell=>c.formula?.kind==='shared' && affected.has(c.formula.sharedIndex)),
    c=>c.formula.sharedIndex);
  for(const [index,cells] of members){
    const master=cells.find(c=>c.formula.role==='master');
    if(!master || master.formula.role!=='master')continue;
    const {start,end,startCell}=master.formula.range;
    if(startCell!==master.reference || start.row!==end.row && start.column!==end.column)continue;
    const axis=start.row===end.row?'column':'row';
    const runs: SharedCell[][]=[];
    for(const cell of cells){
      if(targets.has(cell.reference))continue;
      const prior=runs.at(-1);
      if(prior?.length && itemAt(prior,prior.length-1)[axis]+1===cell[axis])prior.push(cell);
      else runs.push([cell]);
    }
    for(const run of runs){
      const first=itemAt(run, 0),last=itemAt(run,run.length-1);
      const id=first===master?index:allocate();
      for(const cell of run){
        patches.set(cell.reference,(node)=>{
          if(!node || getOoxmlAttribute(node,'','t')!=='shared' ||
            Number(getOoxmlAttribute(node,'','si'))!==index)throw Error('无法定位共享公式成员 '+cell.reference);
          const attr=(key: string,value: string | undefined)=>setOoxmlAttribute(node,ooxmlName('',key,''),value);
          if(cell===first && cell!==master)materializeMember(node,cell);
          if(first===last){
            for(const key of ['t','si','ref'])attr(key,undefined);
          }else{
            attr('t','shared');attr('si',String(id));
            if(cell===first)attr('ref',first.reference+':'+last.reference);
          }
        });
      }
    }
  }
  return patches;
}

export function expandXlsxSharedFollowers(grid: OoxmlXmlElement,ns: string,sheet: XlsxWorksheetModel,targets: Set<string>,active: {columns:ReadonlyMap<number,ReadonlyMap<number,OoxmlXmlElement>>} | undefined,reserved?: number) {
  const groups=groupedFormulas(sheet.cells);
  const removed=new Set(groups.flatMap(cell=>cell.formula?.kind==='shared' && cell.formula.role==='master' &&
    targets.has(cell.reference)?[cell.formula.sharedIndex]:[]));
  const pending=splitLinearGroups(groups,targets,reserved);
  for(const cell of groups){
    if(cell.formula?.kind==='shared' && cell.formula.role==='follower' &&
        removed.has(cell.formula.sharedIndex) && !targets.has(cell.reference))
      pending.set(cell.reference,(node)=>materializeMember(node,cell));
  }
  if(!pending.size)return;
  if(active) {
    for(const [address,patch] of pending) {
      const cell=parseXlsxCellReference(address);
      const node=active.columns.get(cell.row)?.get(cell.column);
      patch(node && firstOoxmlElement(node,ns,'f'));
    }
    return;
  }
  for(const {index,element:row} of resolveXlsxRows(grid,ns)) {
    if(!pending.size) return;
    for(const {address,element} of resolveXlsxCells(row,index,ns)) {
      const patch=pending.get(address);
      if(!patch) continue;
      patch(firstOoxmlElement(element,ns,'f'));
      pending.delete(address);
    }
  }
  if(pending.size)throw Error('共享公式成员缺少原始单元格。');
}

// A newly covered cell must be empty. Existing overrides inside a retained
// group are deliberately left alone when a user edits the master expression.
export function addXlsxSharedFollowers(grid: OoxmlXmlElement,ns: string,sheet: FormulaSheet,master: string,edit: {range:string;sharedIndex:number},retained?: Bounds) {
  const range=parseXlsxCellRangeReference(edit.range);
  const count=(range.end.row-range.start.row+1)*(range.end.column-range.start.column+1);
  if(count>100_000)throw new RangeError('共享公式范围最多 100000 格。');
  const original=byReference(sheet,master)?.formula;
  const replacing=original?.kind==='shared' && original.role==='master';
  if(groupedFormulas(sheet.cells).some(cell=>cell.formula?.kind==='shared' && cell.formula.role==='master' &&
      cell.reference!==master && cell.formula.sharedIndex===edit.sharedIndex))
    throw new Error('工作表中已有相同 si 的共享公式组。');
  const occupied=sheet.cells.some(cell=>cell.reference!==master && contains(range,cell)
    && !(retained && contains(retained,cell))
    && !(replacing && cell.formula?.kind==='shared' && cell.formula.sharedIndex===original.sharedIndex)
    && (cell.formula || cell.formulaMembership || cell.metadata || cell.content && hasContent(cell.content)));
  if(occupied || sheet.mergedRanges.some(merge=>overlaps(range,parseXlsxCellRangeReference(merge.reference))))
    throw new Error('改变共享公式范围会覆盖已有内容、合并区域或其他公式组。');
  const marker=(name: string,value: string)=>({name:ooxmlName('',name,''),value});
  for(let row=range.start.row;row<=range.end.row;row++) {
    let parent: OoxmlXmlElement;
    for(let column=range.start.column;column<=range.end.column;column++) {
      const point={row,column};
      const address=formatXlsxCellReference(point);
      if(address===master || retained && contains(retained,point)) continue;
      parent??=ensureXlsxRow(grid,ns,row);
      const cell=ensureXlsxCell(parent,ns,point);
      cell.children=cell.children.filter(node=>node.kind!=='element' || node.name.namespaceUri!==ns ||
        !['f','v','is'].includes(node.name.localName));
      setOoxmlAttribute(cell,ooxmlName('','t',''),undefined);
      const member=ooxmlElement(ooxmlName(cell.name.prefix,'f',ns),
        [marker('t','shared'),marker('si',String(edit.sharedIndex))]);
      cell.children.unshift(member);
    }
  }
}

export function xlsxFormulaGroup(ast: FormulaSource,sheetId: string,address: string) {
  const sheet=ast.worksheets.get(sheetId);
  if(!sheet || sheet.opaqueSource) throw new Error('找不到公式所在的工作表');
  const point=parseXlsxCellReference(address);
  const reference=formatXlsxCellReference(point);
  const cell=byReference(sheet,reference);
  const candidate=cell?.formula?.kind==='shared'&&cell.formula.role==='follower' ? cell.formula.masterCell
    : cell?.formulaMembership?.kind==='array' ? cell.formulaMembership.masterCell : reference;
  // The owning array range also covers followers with no cached c element.
  const master=(candidate ? byReference(sheet,candidate) : undefined) ?? groupedFormulas(sheet.cells).find(item=>
    item.formula?.kind==='array' && contains(item.formula.range,point));
  const formula=master?.formula;
  if(!formula || formula.kind!=='array' && (formula.kind!=='shared' || formula.role!=='master')) {
    throw new Error('请选择现有共享公式组或传统数组公式的单元格');
  }
  return {sheet,master,formula};
}

export function readXlsxFormulaGroup(ast: FormulaSource,request: {sheet?:unknown;cell?:unknown}) {
  if(typeof request.sheet!=='string' || typeof request.cell!=='string')throw new Error('找不到公式所在的工作表');
  const {master,formula}=xlsxFormulaGroup(ast,request.sheet,request.cell);
  return {kind:formula.kind,master:master.reference,expression:formula.text,range:formula.range.reference};
}

export function editXlsxFormulaGroup(entries: Map<string, Uint8Array>,ast: FormulaSource,
  command: {kind?:string;sheetId?:string;master?:string;expression?:string;groupKind?:string;range?:string}) {
  if(!command.sheetId || !command.master)throw new Error('现有公式组已更改，请重新选择公式');
  const {sheet,master,formula}=xlsxFormulaGroup(ast,command.sheetId,command.master);
  if(master.reference!==command.master || command.groupKind!==formula.kind)
    throw new Error('现有公式组已更改，请重新选择公式');
  const text=String(command.expression??'').replace(/^=/u,'');
  if(!text.trim() || text.length>8192) throw new Error('请输入有效的公式表达式');
  parseXlsxFormula(text);
  const before=formula.range;
  const after=parseXlsxCellRangeReference(command.range??before.reference);
  const belongs=(cell: FormulaCell)=>cell.reference===master.reference || (formula.kind==='shared'
    ? cell.formula?.kind==='shared' && cell.formula.sharedIndex===formula.sharedIndex
    : cell.formulaMembership?.kind==='array' && cell.formulaMembership.masterCell===master.reference);
  if(formula.kind==='shared' && !contains(after,master)) throw new Error('请保留共享公式的主单元格。');
  if(formula.kind==='array' && after.startCell!==master.reference) throw new Error('请保留数组左上角的主单元格');
  if(formula.kind==='array') {
    const count=(after.end.row-after.start.row+1)*(after.end.column-after.start.column+1);
    if(count>1024) throw new Error('数组结果范围最多 1024 格');
    if(sheet.cells.some((cell: FormulaCell)=>contains(after,cell)&&!belongs(cell)&&
      (cell.formula || cell.formulaMembership || cell.metadata || cell.content && hasContent(cell.content))) ||
      sheet.mergedRanges.some((merge)=>overlaps(after,parseXlsxCellRangeReference(merge.reference)))) {
      throw new Error('改变数组范围会覆盖已有内容、合并区域或其他公式组');
    }
  }

  if(text===formula.text&&after.reference===before.reference) return;
  const ns=inspectXlsxPackage(entries).profile.spreadsheetml;
  const rootDocument=readXlsxPartTree(entries, sheet.partPath);
  const root=rootDocument.children.find(node=>node.kind==='element');
  const grid=requireSheetData(root, ns);
  const originalCells=new Map(sheet.cells.filter(belongs).map((item)=>[item.reference,item]));
  for (const {index,element:row} of resolveXlsxRows(grid,ns)) {
    for(const {address,element,reference} of resolveXlsxCells(row,index,ns)) {
      const original=originalCells.get(address);
      if(!original) continue;
      if(formula.kind==='shared' && !contains(after,original)) {
        materializeMember(firstOoxmlElement(element,ns,'f'),original);
        continue;
      }
      if(address===master.reference) {
        const node=firstOoxmlElement(element,ns,'f');
        if(!node) throw new Error('找不到原生公式组主节点');
        setOoxmlAttribute(node,ooxmlName('','ref',''),after.reference);
        node.children=[{kind:'text',value:text}];
      }
      element.children=element.children.filter(child=>child.kind!=='element'||child.name.namespaceUri!==ns||
        !['v','is'].includes(child.name.localName));
      setOoxmlAttribute(element,ooxmlName('','t',''),undefined);
      pruneEmptyCell(grid,row,element,reference,ns);
    }
  }
  if(formula.kind==='shared' && after.reference!==before.reference)
    addXlsxSharedFollowers(grid,ns,sheet,master.reference,{range:after.reference,sharedIndex:formula.sharedIndex},before);
  updateXlsxWorksheetDimension(root,grid,ns);
  writeXlsxPartTree(entries, sheet.partPath, rootDocument);
  invalidateXlsxCalculationChain(entries);
}
