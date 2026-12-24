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
import type { OoxmlXmlText } from '@mokrew/document/opc/ooxml/index';
import { rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { sheetRangeAxis } from '@mokrew/document/sheet-layout';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from './cellReference.js';
import { applyXlsxMoveCellEdit } from './cellTransferEditor.js';
import { rewriteXlsxMovedFormulaReferences } from './formulaReferences.js';
import { moveXlsxRangeRules, retainXlsxRuleIdentities, retargetXlsxRuleDependencies } from './rangeMoveRules.js';
import { newXlsxObjectIdentity } from './objectIdentity.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { rewriteMovedXlsxPackageFormulas } from './rangeMoveDependencies.js';
import { XLSX_DATA_VALIDATION_X14_NAMESPACE, XLSX_DATA_VALIDATION_XM_NAMESPACE } from './dataValidation.js';

type Address = { row: number; column: number };
type Rectangle = { start: Address; end: Address };

export function xlsxRangeMoveBounds(command: Record<string, unknown>) {
  const { sourceSheetId, destinationSheetId, destinationCell } = command;
  const range = command.kind === 'sheet.moveCell' ? command.sourceCell : command.range;
  if (typeof sourceSheetId !== 'string' || !sourceSheetId || typeof destinationSheetId !== 'string'
    || !destinationSheetId || typeof range !== 'string' || typeof destinationCell !== 'string') {
    throw new TypeError('Cut requires a source worksheet, a range, and a destination cell');
  }
  // A cell command was authorized for exactly one address, never an area.
  const point: Address | undefined = command.kind === 'sheet.moveCell' ? parseXlsxCellReference(range) : undefined;
  const source: Rectangle = point ? { start: point, end: point } : parseXlsxCellRangeReference(range);
  const start: Address = parseXlsxCellReference(destinationCell);
  const height = source.end.row - source.start.row + 1;
  const width = source.end.column - source.start.column + 1;
  const axis = sheetRangeAxis(source);
  if (!axis && height * width > 1_000) throw new RangeError('原生剪切和粘贴区域超过 1000 格。');
  const destination: Rectangle = { start, end: { row: start.row + height - 1, column: start.column + width - 1 } };
  formatXlsxCellReference(destination.end);
  return { sourceSheetId, destinationSheetId, source, destination, height, width, axis };
}

function overlaps(left: Rectangle, right: Rectangle): boolean {
  return left.start.row <= right.end.row && left.end.row >= right.start.row
    && left.start.column <= right.end.column && left.end.column >= right.start.column;
}

type Worksheet = ReturnType<typeof parseXlsxWorksheetModel>;
type Transfer = ReturnType<typeof xlsxRangeMoveBounds>;

// Blank cells can replace occupied destinations. Include both populations, and
// do not enumerate the untouched cells in a full row/column selection.
type SparseSheet = {cells:readonly Address[]}
  & Partial<Pick<Worksheet,'comments'|'reviewConversations'|'sparklines'|'hyperlinks'>>;
export function sparseXlsxRangeCells(origin:SparseSheet,target:SparseSheet,transfer:Transfer,associated:boolean): Address[] {
  const {source,destination} = transfer;
  const rowDelta = destination.start.row-source.start.row;
  const columnDelta = destination.start.column-source.start.column;
  const positions = new Map<string,Address>();
  const collect = (model:SparseSheet,bounds:Rectangle,offsetRow:number,offsetColumn:number) => {
    const add = (cell:Address) => {
      if (!overlaps(bounds,{start:cell,end:cell})) return;
      const row = cell.row+offsetRow,column = cell.column+offsetColumn;
      positions.set(row+':'+column,{row,column});
    };
    for (const cell of model.cells) add(cell);
    if (!associated) return;
    for (const entry of [...model.comments??[],...model.reviewConversations??[]]) if(entry.reference) add(parseXlsxCellReference(entry.reference));
    for (const sparkline of model.sparklines??[]) add(parseXlsxCellReference(sparkline.targetCell));
    for (const link of model.hyperlinks??[]) {
      const range:Rectangle = parseXlsxCellRangeReference(link.reference);
      if (!overlaps(bounds,range)) continue;
      if (range.start.row!==range.end.row || range.start.column!==range.end.column) {
        throw new Error('整行列粘贴范围包含跨格超链接 '+link.reference+'。');
      }
      add(range.start);
    }
  };
  collect(origin,source,0,0);
  collect(target,destination,-rowDelta,-columnDelta);
  if (positions.size>1_000) throw new RangeError('原生整行列粘贴最多变更 1000 个现有单元格。');
  return [...positions.values()].sort((a,b)=>a.row-b.row || a.column-b.column);
}

export function applyXlsxRangeMove(entries: Map<string, Uint8Array>, command: Record<string, unknown>): readonly string[] {
  const transfer = xlsxRangeMoveBounds(command);
  const { sourceSheetId, destinationSheetId, source, destination, height, width, axis } = transfer;
  const workbook = parseXlsxWorkbookModel(entries);
  const sameSheet = sourceSheetId === destinationSheetId;
  const rowDelta = destination.start.row - source.start.row;
  const columnDelta = destination.start.column - source.start.column;
  if (sameSheet && !rowDelta && !columnDelta) return [];
  const before = snapshotXlsxPartState(entries);
  const models: Worksheet[] = [];
  const movedMerges = new Map<string,string>();
  const shift = (p:Address) => formatXlsxCellReference({row:p.row+rowDelta,column:p.column+columnDelta});
  const sheets: (typeof workbook.sheets[number])[] = [];
  for (const [id, bounds] of [[sourceSheetId, source], [destinationSheetId, destination]] as const) {
    const entry = workbook.sheets.find((sheet: { id: string }) => sheet.id === id);
    if (!entry || entry.kind !== 'worksheet' || entry.capabilities.content !== 'grid-read-write') {
      throw new Error('原生剪切需要可编辑的工作表。');
    }
    const sheet = parseXlsxWorksheetModel(entries, id, undefined);
    const spill = sheet.cells.find((cell: { formula?: { kind: string; range?: ReturnType<typeof parseXlsxCellRangeReference> } }) =>
      cell.formula?.kind === 'dynamicArray' && cell.formula.range && overlaps(bounds, cell.formula.range));
    if (spill) throw new Error('剪切选区不能与动态数组的溢出区域相交。');
    for (const merge of sheet.mergedRanges) {
      const area=parseXlsxCellRangeReference(merge.reference);
      if (!overlaps(bounds,area)) continue;
      const contained=source.start.row<=area.start.row && source.start.column<=area.start.column &&
        source.end.row>=area.end.row && source.end.column>=area.end.column;
      if (!sameSheet || !contained || axis || command.kind!=='sheet.moveRange') {
        throw new Error('剪切选区需要完整包含合并区域，并在同一工作表中移动。');
      }
      if(sheet.protection?.sheet)throw new Error('不能移动受保护工作表中的合并区域。');
      movedMerges.set(merge.reference,shift(area.start)+':'+shift(area.end));
    }
    // Moving the contents of ordinary data cells does not resize the table.
    // Keep structural rows and columns owned by the table editor.
    for (const table of sheet.tables) {
      const area = parseXlsxCellRangeReference(table.range);
      if (!overlaps(bounds,area)) continue;
      if(movedMerges.size)throw new Error('合并区域不能移入结构化表格。');
      const insideBody = bounds.start.row >= area.start.row + table.headerRowCount
        && bounds.end.row <= area.end.row - table.totalsRowCount
        && bounds.start.column >= area.start.column && bounds.end.column <= area.end.column;
      const columns = table.columns.slice(bounds.start.column-area.start.column,bounds.end.column-area.start.column+1);
      if (!insideBody || columns.length!==width || columns.some((column:{calculatedColumnFormula?:unknown;xmlColumn?:unknown})=>
        column.calculatedColumnFormula || column.xmlColumn)) {
        throw new Error('剪切仅支持表格数据区内的普通单元格。请避开表头、合计行、计算列、映射列和跨表格边界的选区。');
      }
    }
    models.push(sheet);
    sheets.push(entry);
  }
  const [sourceSheet, destinationSheet] = sheets;
  if (!sourceSheet || !destinationSheet) throw new Error('找不到剪切或粘贴的工作表。');
  const order = axis ? sparseXlsxRangeCells(itemAt(models, 0),itemAt(models, 1),transfer,true)
    : Array.from({ length: height * width }, (_, index) => ({
      row:source.start.row + Math.floor(index/width),column:source.start.column + index%width,
    }));
  if (sameSheet && (rowDelta > 0 || (!rowDelta && columnDelta > 0))) order.reverse();
  for (const {row,column} of order) {
    applyXlsxMoveCellEdit(entries, {
      sourceSheetId, destinationSheetId,
      sourceCell: formatXlsxCellReference({ row,column }),
      destinationCell: formatXlsxCellReference({ row:row+rowDelta,column:column+columnDelta }),
    }, { deferRangeRules: true });
  }
  const movement = { source, destination, rowDelta, columnDelta, sourceName: sourceSheet.name,
    destinationName: destinationSheet.name, sheetNames: workbook.sheets.map((sheet:{name:string})=>sheet.name) };
  const namespace = inspectXlsxPackage(entries).profile.spreadsheetml;
  const parts = new Map<string, string>(workbook.sheets.filter((sheet: { kind: string }) => sheet.kind === 'worksheet')
    .map((sheet: { partPath: string; name: string }) => [sheet.partPath, sheet.name]));
  const open = (part: string) => {
    const xml = readXlsxPartTree(entries, part);
    return { part,xml };
  };
  const affected = new Map([...new Set([sourceSheet.partPath,destinationSheet.partPath])].map(part=>[part,open(part)]));
  const sheetsForRules = [...affected.values()].flatMap(({ part,xml }) => {
    const name = parts.get(part);
    const root = name && firstOoxmlElement(xml,namespace,'worksheet');
    const sheet = [sourceSheet, destinationSheet].find(sheet => sheet.partPath === part);
    if (!name || !root || !sheet) return [];
    if(movedMerges.size){
      const list=firstOoxmlElement(root,namespace,'mergeCells');
      const found=new Set<string>();
      if(list)for(const merge of childOoxmlElements(list,namespace,'mergeCell')){
        const ref=getOoxmlAttribute(merge,undefined,'ref')??'';
        const next=movedMerges.get(ref);
        if(!next) continue;
        setOoxmlAttribute(merge,ooxmlName('','ref',''),next);
        found.add(ref);
      }
      if(found.size!==movedMerges.size)throw new Error('合并区域包含当前无法安全移动的分支。');
    }
    retainXlsxRuleIdentities(root, parseXlsxWorksheetModel(entries, sheet.id, undefined));
    return [{ name,root }];
  });
  const changedRules = moveXlsxRangeRules(sheetsForRules,movement,() => newXlsxObjectIdentity(entries));
  for (const part of [workbook.partPath,...parts.keys()]) {
    const { xml } = affected.get(part) ?? open(part);
    const sheetName = parts.get(part);
    const ruleRoot = sheetName && !affected.has(part) && firstOoxmlElement(xml,namespace,'worksheet');
    let changed = sheetName ? (movedMerges.size>0&&part===sourceSheet.partPath) || changedRules.has(sheetName) || Boolean(ruleRoot && retargetXlsxRuleDependencies(ruleRoot,sheetName,movement)) : false;
    const previousAt = (address?: string) => {
      if (!sameSheet && sheetName === movement.destinationName && address) {
        const spot = parseXlsxCellReference(itemAt(address.split(':',1), 0));
        if (overlaps(destination,{start:spot,end:spot})) return movement.sourceName;
      }
      return sheetName;
    };
    const rewrite = (formula: ReturnType<typeof firstOoxmlElement>, previous?: string) => {
      changed=rewriteFormulaHost(formula,text=>rewriteXlsxMovedFormulaReferences(text,movement,previous,sheetName ?? previous)) || changed;
    };
    visitFormulaElements(xml, (element) => {
      if (sheetName && element.name.namespaceUri===XLSX_DATA_VALIDATION_X14_NAMESPACE) {
        const xm=XLSX_DATA_VALIDATION_XM_NAMESPACE;
        if (element.name.localName==='sparkline') {
          const address = (firstOoxmlElement(element,xm,'sqref')?.children.find((node:{kind:string})=>node.kind==='text') as OoxmlXmlText)?.value;
          rewrite(firstOoxmlElement(element,xm,'f'),previousAt(address));
        }
        if (element.name.localName==='sparklineGroup') {
          const sparks=firstOoxmlElement(element,element.name.namespaceUri,'sparklines');
          const first=sparks && childOoxmlElements(sparks,element.name.namespaceUri,'sparkline')[0];
          const address=first && (firstOoxmlElement(first,xm,'sqref')?.children.find((node:{kind:string})=>node.kind==='text') as OoxmlXmlText)?.value;
          rewrite(firstOoxmlElement(element,xm,'f'),previousAt(address));
        }
        return;
      }
      if (element.name.namespaceUri !== namespace) return;
      if (sheetName && element.name.localName === 'c') {
        rewrite(firstOoxmlElement(element,namespace,'f'),previousAt(getOoxmlAttribute(element,undefined,'r')));
      } else if (sheetName && element.name.localName==='hyperlink') {
        rewrite(element,previousAt(getOoxmlAttribute(element,undefined,'ref')));
      } else if (!sheetName && element.name.localName === 'definedName') {
        const name = getOoxmlAttribute(element, undefined, 'name');
        if (name?.toLowerCase().startsWith('_xlnm.')) return;
        const index = getOoxmlAttribute(element, undefined, 'localSheetId');
        rewrite(element,index===undefined ? undefined : workbook.sheets[Number(index)]?.name);
      }
    });
    if (changed) writeXlsxPartTree(entries, part, xml);
  }
  const chartSheets=workbook.sheets.filter((sheet:{kind:string})=>sheet.kind==='chartSheet')
    .map((sheet:{partPath:string;name:string})=>[sheet.partPath,sheet.name] as const);
  rewriteMovedXlsxPackageFormulas(entries,new Map([...parts,...chartSheets]),namespace,movement);
  return diffXlsxPartState(before, entries);
}
