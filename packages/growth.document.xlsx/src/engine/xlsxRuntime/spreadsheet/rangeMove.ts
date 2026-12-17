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
  const axis = command.kind==='sheet.copyRange' ? sheetRangeAxis(source) : undefined;
  if (!axis && height * width > 1_000) throw new RangeError('原生剪切和粘贴区域超过 1000 格。');
  const destination: Rectangle = { start, end: { row: start.row + height - 1, column: start.column + width - 1 } };
  formatXlsxCellReference(destination.end);
  return { sourceSheetId, destinationSheetId, source, destination, height, width, axis };
}

function overlaps(left: Rectangle, right: Rectangle): boolean {
  return left.start.row <= right.end.row && left.end.row >= right.start.row
    && left.start.column <= right.end.column && left.end.column >= right.start.column;
}

export function applyXlsxRangeMove(entries: Map<string, Uint8Array>, command: Record<string, unknown>): readonly string[] {
  const { sourceSheetId, destinationSheetId, source, destination, height, width } = xlsxRangeMoveBounds(command);
  const workbook = parseXlsxWorkbookModel(entries);
  const sameSheet = sourceSheetId === destinationSheetId;
  const rowDelta = destination.start.row - source.start.row;
  const columnDelta = destination.start.column - source.start.column;
  if (sameSheet && !rowDelta && !columnDelta) return [];
  const before = snapshotXlsxPartState(entries);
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
      if (overlaps(bounds,parseXlsxCellRangeReference(merge.reference))) {
        throw new Error('剪切选区不能与合并单元格相交。');
      }
    }
    // Moving the contents of ordinary data cells does not resize the table.
    // Keep structural rows and columns owned by the table editor.
    for (const table of sheet.tables) {
      const area = parseXlsxCellRangeReference(table.range);
      if (!overlaps(bounds,area)) continue;
      const insideBody = bounds.start.row >= area.start.row + table.headerRowCount
        && bounds.end.row <= area.end.row - table.totalsRowCount
        && bounds.start.column >= area.start.column && bounds.end.column <= area.end.column;
      const columns = table.columns.slice(bounds.start.column-area.start.column,bounds.end.column-area.start.column+1);
      if (!insideBody || columns.length!==width || columns.some((column:{calculatedColumnFormula?:unknown;xmlColumn?:unknown})=>
        column.calculatedColumnFormula || column.xmlColumn)) {
        throw new Error('剪切仅支持表格数据区内的普通单元格。请避开表头、合计行、计算列、映射列和跨表格边界的选区。');
      }
    }
    sheets.push(entry);
  }
  const [sourceSheet, destinationSheet] = sheets;
  if (!sourceSheet || !destinationSheet) throw new Error('找不到剪切或粘贴的工作表。');
  const order = Array.from({ length: height * width }, (_, index) => index);
  if (sameSheet && (rowDelta > 0 || (!rowDelta && columnDelta > 0))) order.reverse();
  for (const index of order) {
    const row = Math.floor(index / width);
    const column = index % width;
    applyXlsxMoveCellEdit(entries, {
      sourceSheetId, destinationSheetId,
      sourceCell: formatXlsxCellReference({ row: source.start.row + row, column: source.start.column + column }),
      destinationCell: formatXlsxCellReference({ row: destination.start.row + row, column: destination.start.column + column }),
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
    retainXlsxRuleIdentities(root, parseXlsxWorksheetModel(entries, sheet.id, undefined));
    return [{ name,root }];
  });
  const changedRules = moveXlsxRangeRules(sheetsForRules,movement,() => newXlsxObjectIdentity(entries));
  for (const part of [workbook.partPath,...parts.keys()]) {
    const { xml } = affected.get(part) ?? open(part);
    const sheetName = parts.get(part);
    const ruleRoot = sheetName && !affected.has(part) && firstOoxmlElement(xml,namespace,'worksheet');
    let changed = sheetName ? changedRules.has(sheetName) || Boolean(ruleRoot && retargetXlsxRuleDependencies(ruleRoot,sheetName,movement)) : false;
    const previousAt = (address?: string) => {
      if (!sameSheet && sheetName === movement.destinationName && address) {
        const spot = parseXlsxCellReference(address.split(':',1)[0]!);
        if (overlaps(destination,{start:spot,end:spot})) return movement.sourceName;
      }
      return sheetName;
    };
    const rewrite = (formula: ReturnType<typeof firstOoxmlElement>, previous?: string) => {
      changed=rewriteFormulaHost(formula,text=>rewriteXlsxMovedFormulaReferences(text,movement,previous,sheetName ?? previous)) || changed;
    };
    visitFormulaElements(xml, (element: ReturnType<typeof firstOoxmlElement>) => {
      if (sheetName && element.name.namespaceUri===XLSX_DATA_VALIDATION_X14_NAMESPACE) {
        const xm=XLSX_DATA_VALIDATION_XM_NAMESPACE;
        if (element.name.localName==='sparkline') {
          const address = firstOoxmlElement(element,xm,'sqref')?.children.find((node:{kind:string})=>node.kind==='text')?.value;
          rewrite(firstOoxmlElement(element,xm,'f'),previousAt(address));
        }
        if (element.name.localName==='sparklineGroup') {
          const sparks=firstOoxmlElement(element,element.name.namespaceUri,'sparklines');
          const first=sparks && childOoxmlElements(sparks,element.name.namespaceUri,'sparkline')[0];
          const address=first && firstOoxmlElement(first,xm,'sqref')?.children.find((node:{kind:string})=>node.kind==='text')?.value;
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
