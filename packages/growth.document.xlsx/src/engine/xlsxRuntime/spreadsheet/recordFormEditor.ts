// @ts-nocheck
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { firstOoxmlElement, getOoxmlAttribute, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference } from './cellReference.js';
import { translateXlsxFormulaA1References } from './formulaReferences.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension,
  xlsxRowHasNoSemanticContent } from './worksheetGridXml.js';

export function appendXlsxNativeRecordGrid(entries, edit) {
  const ns = inspectXlsxPackage(entries).profile.spreadsheetml;
  const sheet = parseXlsxWorkbookModel(entries).sheets.find(({id}) => id === edit.sheetId);
  if (!sheet) throw new Error('XLSX record worksheet is unavailable');
  const worksheet = parseOoxmlXml(readArchiveText(entries,sheet.partPath),sheet.partPath);
  const root = worksheet.children.find(node => node.kind === 'element');
  const sheetData = firstOoxmlElement(root,ns,'sheetData');
  const attr = name => ooxmlName('',name,'');
  const rows = new Map(resolveXlsxRows(sheetData,ns).filter(({index})=>index>=edit.row && index<=edit.expansion)
    .map(({element,index})=>[index,element]));
  const inColumns = column => column >= edit.startColumn && column <= edit.endColumn;
  const source = new Map([...rows].map(([row,element]) => {
    const cells = [];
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
  writeArchiveText(entries,sheet.partPath,serializeOoxmlXml(worksheet));
  if (!edit.tablePart) return;
  const part = parseOoxmlXml(readArchiveText(entries,edit.tablePart),edit.tablePart);
  const table = part.children.find(node => node.kind === 'element');
  if (getOoxmlAttribute(table,undefined,'ref') !== edit.previousRange) throw new Error('The native table range changed before the record could be added');
  setOoxmlAttribute(table,attr('ref'),edit.nextRange);
  const filter = firstOoxmlElement(table,ns,'autoFilter');
  if (filter) setOoxmlAttribute(filter,attr('ref'),edit.filterRange);
  writeArchiveText(entries,edit.tablePart,serializeOoxmlXml(part));
}
