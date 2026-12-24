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
import type { RowCompactionEdit } from './gridEdits.js';
import { resizeRecordTable } from './recordFormEditor.js';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { firstOoxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { translateXlsxFormulaA1References } from './formulaReferences.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { requireSheetData, ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension,
  xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent } from './worksheetGridXml.js';

export function compactXlsxNativeRows(entries: Map<string, Uint8Array>, edit: Omit<RowCompactionEdit,'kind'>) {
  const inspection = inspectXlsxPackage(entries);
  const ns = inspection.profile.spreadsheetml;
  const sheet = parseXlsxWorkbookModel(entries).sheets.find(sheet => sheet.id === edit.sheetId);
  if (!sheet) throw new Error('XLSX compaction worksheet is unavailable');
  const worksheet = readXlsxPartTree(entries, sheet.partPath);
  const root = worksheet.children.find(node => node.kind === 'element');
  const sheetData = requireSheetData(root, ns);
  const range = parseXlsxCellRangeReference(edit.range);
  const inColumns = (column: number) => column >= range.start.column && column <= range.end.column;
  const originalRows = new Map(resolveXlsxRows(sheetData, ns).filter(row => row.index >= edit.first && row.index <= range.end.row)
    .map(({element,index}) => [index,{ row:element, cells:new Map(resolveXlsxCells(element,index,ns).filter(cell => inColumns(cell.reference.column))
      .map(cell => [cell.reference.column,structuredClone(cell.element)])) }]));
  for (let row=edit.first; row<=range.end.row; row+=1) {
    const prior = originalRows.get(row);
    const sourceRow = edit.retained[row-edit.first];
    const source = sourceRow === undefined ? undefined : originalRows.get(sourceRow);
    if (row===sourceRow || !prior && !source) continue;
    const dest = prior?.row ?? ensureXlsxRow(sheetData,ns,row);
    const existing = resolveXlsxCells(dest,row,ns);
    for (const {element:cell,reference} of existing) {
      setOoxmlAttribute(cell,ooxmlName('','r',''),formatXlsxCellReference(reference));
      if (!inColumns(reference.column)) continue;
      if (sourceRow === undefined) {
        setOoxmlAttribute(cell,ooxmlName('','t',''),undefined);
        for (const name of ['cm','vm','ph']) setOoxmlAttribute(cell,ooxmlName('',name,''),undefined);
        cell.children = cell.children.filter(item => item.kind !== 'element'
          || item.name.namespaceUri !== ns || !['v','f','is'].includes(item.name.localName));
        if (!xlsxCellHasNoSemanticContent(cell)) continue;
      }
      dest.children.splice(dest.children.indexOf(cell),1);
    }
    if (source && sourceRow !== undefined) for (const [column, cell] of source.cells) {
      const ref = formatXlsxCellReference({row,column});
      setOoxmlAttribute(cell,ooxmlName('','r',''),ref);
      if (Object.hasOwn(edit.styles,ref)) setOoxmlAttribute(cell,ooxmlName('','s',''),String(edit.styles[ref]));
      const formula = firstOoxmlElement(cell,ns,'f');
      if (formula) {
        const value=formula.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('');
        formula.children = [{kind:'text',value:translateXlsxFormulaA1References(value,row-sourceRow,0)}];
      }
      const placeholder = ensureXlsxCell(dest,ns,{row,column});
      dest.children[dest.children.indexOf(placeholder)] = cell;
    }
    if (xlsxRowHasNoSemanticContent(dest)) sheetData.children.splice(sheetData.children.indexOf(dest),1);
  }
  updateXlsxWorksheetDimension(root,sheetData,ns);
  writeXlsxPartTree(entries, sheet.partPath, worksheet);
  resizeRecordTable(entries,edit,ns);
}
