// @ts-nocheck
import { groupedFormulas } from '../ast/gridIndex.js';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import {readArchiveText,writeArchiveText} from '@mokrew/document/opc/opc/package';
import {firstOoxmlElement,ooxmlName,parseOoxmlXml,serializeOoxmlXml,setOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {formatXlsxCellReference,parseXlsxCellRangeReference,parseXlsxCellReference} from './cellReference.js';
import {parseXlsxFormula} from './formulaLanguage.js';
import {inspectXlsxPackage} from './package.js';
import {invalidateXlsxCalculationChain} from './calculationChain.js';
import {resolveXlsxCells,resolveXlsxRows,updateXlsxWorksheetDimension,xlsxCellHasNoSemanticContent,
  xlsxRowHasNoSemanticContent} from './worksheetGridXml.js';

const overlaps=(left,right)=>left.start.row<=right.end.row&&left.end.row>=right.start.row
  && left.start.column<=right.end.column&&left.end.column>=right.start.column;
const contains=(range,cell)=>cell.row>=range.start.row&&cell.row<=range.end.row
  && cell.column>=range.start.column&&cell.column<=range.end.column;
function byReference(sheet,reference) { return sheet.cells.find(item=>item.reference===reference); }

export function assertXlsxArrayWriteRange(ast,command) {
  const single = ['sheet.setCell','sheet.setTypedCell','sheet.setSharedString','sheet.setRichValue'].includes(command.kind);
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
  for (const {formula} of groupedFormulas(sheet.cells)) {
    if (formula?.kind!=='array' || !overlaps(formula.range,write)) continue;
    if (contains(write,formula.range.start) && contains(write,formula.range.end)) continue;
    throw new Error('不能修改传统数组公式的一部分 '+formula.range.reference+'。请打开“编辑公式组”或选择整个结果区域。');
  }
}

export function xlsxFormulaGroup(ast,sheetId,address) {
  const sheet=ast.worksheets.get(sheetId);
  if(!sheet || sheet.opaqueSource) throw new Error('找不到公式所在的工作表');
  const reference=formatXlsxCellReference(parseXlsxCellReference(address));
  const cell=byReference(sheet,reference);
  const candidate=cell?.formula?.kind==='shared'&&cell.formula.role==='follower' ? cell.formula.masterCell
    : cell?.formulaMembership?.kind==='array' ? cell.formulaMembership.masterCell : reference;
  const master=byReference(sheet,candidate);
  const formula=master?.formula;
  if(!formula || formula.kind!=='array' && (formula.kind!=='shared' || formula.role!=='master')) {
    throw new Error('请选择现有共享公式组或传统数组公式的单元格');
  }
  return {sheet,master,formula};
}

export function readXlsxFormulaGroup(ast,request) {
  const {master,formula}=xlsxFormulaGroup(ast,request.sheet,request.cell);
  return {kind:formula.kind,master:master.reference,expression:formula.text,range:formula.range.reference};
}

export function editXlsxFormulaGroup(entries,ast,command) {
  const {sheet,master,formula}=xlsxFormulaGroup(ast,command.sheetId,command.master);
  if(master.reference!==command.master || command.groupKind!==formula.kind)
    throw new Error('现有公式组已更改，请重新选择公式');
  const text=String(command.expression??'').trim().replace(/^=/u,'');
  if(!text || text.length>8192) throw new Error('请输入有效的公式表达式');
  parseXlsxFormula(text);
  const before=formula.range;
  const after=formula.kind==='array' ? parseXlsxCellRangeReference(command.range??before.reference) : before;
  const belongs=cell=>cell.reference===master.reference || (formula.kind==='shared'
    ? cell.formula?.kind==='shared' && cell.formula.sharedIndex===formula.sharedIndex
    : cell.formulaMembership?.kind==='array' && cell.formulaMembership.masterCell===master.reference);
  if(after.startCell!==master.reference) throw new Error('请保留数组左上角的主单元格');
  if(formula.kind==='array') {
    const count=(after.end.row-after.start.row+1)*(after.end.column-after.start.column+1);
    if(count>1024) throw new Error('数组结果范围最多 1024 格');
    if(sheet.cells.some(cell=>contains(after,cell)&&!belongs(cell)&&
      (cell.formula || cell.formulaMembership || cell.metadata || cell.content && cell.content.kind!=='blank')) ||
      sheet.mergedRanges.some(merge=>overlaps(after,parseXlsxCellRangeReference(merge.reference)))) {
      throw new Error('改变数组范围会覆盖已有内容、合并区域或其他公式组');
    }
  }

  if(text===formula.text&&after.reference===before.reference) return;
  const ns=inspectXlsxPackage(entries).profile.spreadsheetml;
  const rootDocument=readXlsxPartTree(entries, sheet.partPath);
  const root=rootDocument.children.find(node=>node.kind==='element');
  const grid=firstOoxmlElement(root,ns,'sheetData');
  const originalCells=new Map(sheet.cells.filter(belongs).map(item=>[item.reference,item]));
  for (const {index,element:row} of resolveXlsxRows(grid,ns)) {
    for(const {address,element} of resolveXlsxCells(row,index,ns)) {
      if(!originalCells.has(address)) continue;
      if(address===master.reference) {
        const node=firstOoxmlElement(element,ns,'f');
        if(!node) throw new Error('找不到原生公式组主节点');
        setOoxmlAttribute(node,ooxmlName('','ref',''),after.reference);
        node.children=[{kind:'text',value:text}];
      }
      element.children=element.children.filter(child=>child.kind!=='element'||child.name.namespaceUri!==ns||
        !['v','is'].includes(child.name.localName));
      setOoxmlAttribute(element,ooxmlName('','t',''),undefined);
      if(xlsxCellHasNoSemanticContent(element)) row.children.splice(row.children.indexOf(element),1);
    }
    if(xlsxRowHasNoSemanticContent(row)) grid.children.splice(grid.children.indexOf(row),1);
  }
  updateXlsxWorksheetDimension(root,grid,ns);
  writeXlsxPartTree(entries, sheet.partPath, rootDocument);
  invalidateXlsxCalculationChain(entries);
}
