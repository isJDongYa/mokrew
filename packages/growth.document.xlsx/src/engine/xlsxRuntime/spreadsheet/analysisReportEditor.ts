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
import type { AnalysisCellsEdit } from './gridEdits.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellReference } from './cellReference.js';
import { validateXlsxTypedCellContent, writeXlsxTypedCellContent } from './cellContent.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { syncDeclaredSharedStringCount } from './sharedStrings.js';
import { writeConsolidation } from './consolidation.js';
import { requireSheetData, ensureXlsxCell, ensureXlsxRow, resolveXlsxRows, updateXlsxWorksheetDimension,
  xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent } from './worksheetGridXml.js';

export function applyXlsxNativeReportCellWrites(entries: Map<string, Uint8Array>,edit: Omit<AnalysisCellsEdit,'kind'> & Partial<Pick<AnalysisCellsEdit,'kind'>>) {
  const ns=inspectXlsxPackage(entries).profile.spreadsheetml;
  const workbook=parseXlsxWorkbookModel(entries);
  const sheet=workbook.sheets.find(item=>item.id===edit.sheetId && item.kind==='worksheet');
  if(!sheet) throw new Error('XLSX report worksheet is unavailable');
  const document=readXlsxPartTree(entries, sheet.partPath);
  const root=document.children.find(node=>node.kind==='element');
  const sheetData=requireSheetData(root, ns);
  const rows=new Map(resolveXlsxRows(sheetData,ns).map(({element,index})=>[index,element]));
  const touched=new Set<OoxmlXmlElement>();
  let replacedShared=false;
  for(const {cell:address,content,formula,styleIndex} of edit.writes) {
    // Report plans write scalar formulas and literal inline strings; grouped formulas and metadata use their existing path.
    validateXlsxTypedCellContent(content,formula,0,workbook.properties.dateSystem,address);
    const reference=parseXlsxCellReference(address);
    const row=rows.get(reference.row) ?? ensureXlsxRow(sheetData,ns,reference.row);
    rows.set(reference.row,row);
    touched.add(row);
    const cell=ensureXlsxCell(row,ns,reference);
    replacedShared ||= getOoxmlAttribute(cell,undefined,'t')==='s';
    writeXlsxTypedCellContent(cell,ns,content,formula,workbook.properties.dateSystem,address);
    if (styleIndex!==undefined) setOoxmlAttribute(cell,ooxmlName('','s',''),String(styleIndex));
    if(xlsxCellHasNoSemanticContent(cell)) row.children.splice(row.children.indexOf(cell),1);
  }
  for(const row of touched) if(xlsxRowHasNoSemanticContent(row)) sheetData.children.splice(sheetData.children.indexOf(row),1);
  if (edit.writes.length) updateXlsxWorksheetDimension(root,sheetData,ns);
  if (root && edit.dataConsolidate) writeConsolidation(root,edit.dataConsolidate);
  writeXlsxPartTree(entries, sheet.partPath, document);
  // Staged grid writes already carry the final AST reference counts.
  if (replacedShared && edit.kind!=='sheet.writeAnalysisCells') return syncDeclaredSharedStringCount(entries);
  return undefined;
}
