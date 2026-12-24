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
import type { XlsxWorkbookSheetModel, XlsxWorksheetModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement, XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { formatXlsxCellReference } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { ensureXlsxCellStyle } from './styleEditor.js';
import { defaultXlsxStylesModel, parseXlsxStylesModel, resolveXlsxTableStyle, tableStyleCascade } from './styles.js';
import { resolveXlsxCells, resolveXlsxRows, selectedSheetData, updateXlsxWorksheetDimension } from './worksheetGridXml.js';

// Merge only the missing, newly styled cells and rows into the selected source
// grid. Do not repeatedly enumerate the worksheet for each blank in a band.
type IndexedElement = {element: OoxmlXmlElement;index:number};
function insertMissing(parent: OoxmlXmlElement, existing: readonly IndexedElement[], missing: readonly IndexedElement[]) {
    if (!missing.length) return;
    const indices = new Map(existing.map(({element,index}) => [element,index]));
    const children: OoxmlXmlElement['children'][number][] = [];
    let next = 0;
    for (const child of parent.children) {
        const index = child.kind === 'element' ? indices.get(child) ?? Infinity : -1;
        while (next < missing.length && itemAt(missing, next).index < index) children.push(itemAt(missing, next++).element);
        children.push(child);
    }
    while (next < missing.length) children.push(itemAt(missing, next++).element);
    parent.children = children;
}

export function preserveTableAppearance(entries: Map<string, Uint8Array>, sheet: XlsxWorkbookSheetModel, worksheet: XlsxWorksheetModel, table: import('./table.js').WorksheetTable, range: XlsxCellRangeReference) {
    if (!table.style) return;
    const parsed = parseXlsxStylesModel(entries);
    const styles = parsed?.cellFormats.length ? parsed : defaultXlsxStylesModel();
    const native = resolveXlsxTableStyle(styles, undefined, table.style.name, false, true);
    if (!native) return;
    const {start,end} = range;
    const patchAt = tableStyleCascade(styles, table, {startRow:start.row,endRow:end.row,
        startColumn:start.column,endColumn:end.column}, native.regions);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const ns = inspectXlsxPackage(entries).profile.spreadsheetml;
    const root = document.children.find(node => node.kind === 'element');
    const data = selectedSheetData(root,ns);
    if (!data) throw new Error('无法保留表格的单元格样式。');
    const rows = resolveXlsxRows(data,ns);
    const rowMap = new Map(rows.map(({index,element}) => [index,element]));
    const rowStyle = new Map(worksheet.rows.filter(r=>r.customFormat).map(r=>[r.index,r.styleIndex]));
    const colStyle = new Map<number,number>();
    for (const span of worksheet.columnRanges) {
        if (span.styleIndex === undefined) continue;
        for (let c=Math.max(start.column,span.min);c<=Math.min(end.column,span.max);c++) colStyle.set(c,span.styleIndex);
    }
    const formats = new Map<string,number>();
    const newRows: { index: number; element: OoxmlXmlElement; }[] = [];
    let changed = false, expanded = false;
    const create = (parent: OoxmlXmlElement,tag: string,r: string) => ooxmlElement(ooxmlName(parent.name.prefix,tag,ns),
        [{name:ooxmlName('','r',''),value:r}]);
    for (let row=start.row;row<=end.row;row++) {
        const line = rowMap.get(row) ?? create(data,'row',String(row));
        const cells = resolveXlsxCells(line,row,ns).map(({element,reference}) => ({index:reference.column,element}));
        const cellMap = new Map(cells.map(({index,element}) => [index,element]));
        const newCells: { index: number; element: OoxmlXmlElement; }[] = [];
        for (let column=start.column;column<=end.column;column++) {
            const addr = formatXlsxCellReference({row,column});
            const base = worksheet.cellPresentations.get(addr)?.effectiveStyleIndex
                ?? rowStyle.get(row) ?? colStyle.get(column) ?? 0;
            const patch = patchAt(row,column,base);
            if (!Object.keys(patch).length) continue;
            const key = base+':'+JSON.stringify(patch);
            if (!formats.has(key)) formats.set(key,ensureXlsxCellStyle(entries,patch,base));
            const index = formats.get(key);
            if (index === base) continue;
            let cell = cellMap.get(column);
            if (!cell) {
                cell = create(line,'c',addr);
                newCells.push({index:column,element:cell});
                expanded = true;
            }
            setOoxmlAttribute(cell,ooxmlName('','s',''),String(index));
            changed = true;
        }
        insertMissing(line,cells,newCells);
        if (newCells.length && !rowMap.has(row)) newRows.push({index:row,element:line});
    }
    if (!changed) return;
    insertMissing(data,rows,newRows);
    if (expanded) updateXlsxWorksheetDimension(root,data,ns);
    writeXlsxPartTree(entries,sheet.partPath,document);
}
