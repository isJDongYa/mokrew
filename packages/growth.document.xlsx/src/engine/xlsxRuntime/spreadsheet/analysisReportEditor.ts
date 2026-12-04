// @ts-nocheck
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { firstOoxmlElement, parseOoxmlXml, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellReference } from './cellReference.js';
import { validateXlsxTypedCellContent, writeXlsxTypedCellContent } from './cellContent.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { ensureXlsxCell, ensureXlsxRow, resolveXlsxRows, updateXlsxWorksheetDimension,
  xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent } from './worksheetGridXml.js';

export function applyXlsxNativeReportCellWrites(entries,edit) {
  const ns=inspectXlsxPackage(entries).profile.spreadsheetml;
  const workbook=parseXlsxWorkbookModel(entries);
  const sheet=workbook.sheets.find(item=>item.id===edit.sheetId && item.kind==='worksheet');
  if(!sheet) throw new Error('XLSX report worksheet is unavailable');
  const source=readArchiveText(entries,sheet.partPath);
  const document=parseOoxmlXml(source,sheet.partPath);
  const root=document.children.find(node=>node.kind==='element');
  const sheetData=firstOoxmlElement(root,ns,'sheetData');
  const rows=new Map(resolveXlsxRows(sheetData,ns).map(({element,index})=>[index,element]));
  const touched=new Set();
  for(const {cell:address,content,formula} of edit.writes) {
    // Report plans write scalar formulas and literal inline strings; grouped formulas and metadata use their existing path.
    validateXlsxTypedCellContent(content,formula,0,workbook.properties.dateSystem,address);
    const reference=parseXlsxCellReference(address);
    const row=rows.get(reference.row) ?? ensureXlsxRow(sheetData,ns,reference.row);
    rows.set(reference.row,row);
    touched.add(row);
    const cell=ensureXlsxCell(row,ns,reference);
    writeXlsxTypedCellContent(cell,ns,content,formula,workbook.properties.dateSystem,address);
    if(xlsxCellHasNoSemanticContent(cell)) row.children.splice(row.children.indexOf(cell),1);
  }
  for(const row of touched) if(xlsxRowHasNoSemanticContent(row)) sheetData.children.splice(sheetData.children.indexOf(row),1);
  updateXlsxWorksheetDimension(root,sheetData,ns);
  const changed=serializeOoxmlXml(document);
  if(changed!==source) writeArchiveText(entries,sheet.partPath,changed);
}
