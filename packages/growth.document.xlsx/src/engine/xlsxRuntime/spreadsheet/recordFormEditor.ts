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
import type { RecordAppendEdit, RecordTableResize } from './gridEdits.js';
import type { XlsxSortStateModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference } from './cellReference.js';
import { translateXlsxFormulaA1References } from './formulaReferences.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { requireSheetData, ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension,
  xlsxRowHasNoSemanticContent } from './worksheetGridXml.js';

const attr = (name: string) => ooxmlName('',name,'');

export function appendXlsxNativeRecordGrid(entries: Map<string, Uint8Array>, edit: RecordAppendEdit) {
  const ns = inspectXlsxPackage(entries).profile.spreadsheetml;
  const sheet = parseXlsxWorkbookModel(entries).sheets.find(({id}) => id === edit.sheetId);
  if (!sheet) throw new Error('XLSX record worksheet is unavailable');
  const worksheet = readXlsxPartTree(entries, sheet.partPath);
  const root = worksheet.children.find(node => node.kind === 'element');
  const sheetData = requireSheetData(root, ns);
  const rows = new Map(resolveXlsxRows(sheetData,ns).filter(({index})=>index>=edit.row && index<=edit.expansion)
    .map(({element,index})=>[index,element]));
  const inColumns = (column: number) => column >= edit.startColumn && column <= edit.endColumn;
  const source = new Map([...rows].map(([row,element]) => {
    const cells: { cell: OoxmlXmlElement; column: number; }[] = [];
    for (const {element:cell,reference} of resolveXlsxCells(element,row,ns)) {
      setOoxmlAttribute(cell,attr('r'),formatXlsxCellReference(reference));
      if (!inColumns(reference.column)) continue;
      if (row < edit.expansion) cells.push({cell,column:reference.column});
      element.children.splice(element.children.indexOf(cell),1);
    }
    return [row,cells];
  }));
  for (const [from,cells] of source) {
    if (!cells.length) continue;
    const to = from+1;
    const target = rows.get(to) ?? ensureXlsxRow(sheetData,ns,to);
    rows.set(to,target);
    for (const {cell,column} of cells) {
      const ref = formatXlsxCellReference({row:to,column});
      setOoxmlAttribute(cell,attr('r'),ref);
      if (Object.hasOwn(edit.movedStyles,ref)) setOoxmlAttribute(cell,attr('s'),String(edit.movedStyles[ref]));
      const formula = firstOoxmlElement(cell,ns,'f');
      if (formula) {
        const text = formula.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('');
        formula.children = [{kind:'text',value:translateXlsxFormulaA1References(text,1,0)}];
      }
      const placeholder = ensureXlsxCell(target,ns,{row:to,column});
      target.children[target.children.indexOf(placeholder)] = cell;
    }
  }
  if (Object.keys(edit.styles).length) {
    const target = rows.get(edit.row) ?? ensureXlsxRow(sheetData,ns,edit.row);
    rows.set(edit.row,target);
    for (let column=edit.startColumn;column<=edit.endColumn;column+=1) {
      const ref = formatXlsxCellReference({row:edit.row,column});
      if (Object.hasOwn(edit.styles,ref)) setOoxmlAttribute(ensureXlsxCell(target,ns,{row:edit.row,column}),attr('s'),String(edit.styles[ref]));
    }
  }
  for (const row of rows.values()) if (xlsxRowHasNoSemanticContent(row)) sheetData.children.splice(sheetData.children.indexOf(row),1);
  updateXlsxWorksheetDimension(root,sheetData,ns);
  writeXlsxPartTree(entries, sheet.partPath, worksheet);
  resizeRecordTable(entries,edit,ns);
}

export function resizeRecordTable(entries: Map<string, Uint8Array>,edit: RecordTableResize,ns: string) {
  if (!edit.tablePart) return;
  const part = readXlsxPartTree(entries, edit.tablePart);
  const table = part.children.find(node => node.kind === 'element');
  if (!table || getOoxmlAttribute(table,undefined,'ref') !== edit.previousRange) throw new Error('The native table range changed before the records could be updated');
  setOoxmlAttribute(table,attr('ref'),edit.nextRange);
  const children=(parent: OoxmlXmlElement,name: string)=>childOoxmlElements(parent).filter(n=>n.name.namespaceUri===ns&&n.name.localName===name);
  const [filter] = children(table,'autoFilter');
  if (filter) setOoxmlAttribute(filter,attr('ref'),edit.filterRange);
  function resizeSort(parent: OoxmlXmlElement | undefined,state: XlsxSortStateModel | undefined) {
    if (!state) return;
    const sort=parent&&children(parent,'sortState')[0];
    const keys=sort&&children(sort,'sortCondition');
    if(!keys||keys.length!==state.conditions.length)
      throw new Error('无法安全缩短含备用内容的表格排序。');
    setOoxmlAttribute(sort,attr('ref'),state.reference);
    keys.forEach((key,i)=>setOoxmlAttribute(key,attr('ref'),itemAt(state.conditions, i).reference));
  }
  resizeSort(table,edit.tableSort);
  resizeSort(filter,edit.filterSort);
  writeXlsxPartTree(entries, edit.tablePart, part);
}
