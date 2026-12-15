// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/worksheetGridXml.mjs
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, MAX_XLSX_ROW, parseXlsxCellRangeReference, parseXlsxCellReference, } from './cellReference.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function resolveXlsxRows(sheetData, namespaceUri) {
    let previous = 0;
    return childOoxmlElements(sheetData, namespaceUri, 'row').map((element) => {
        const raw = getOoxmlAttribute(element, undefined, 'r');
        const index = raw === undefined ? previous + 1 : parseRowIndex(raw);
        if (index <= previous) {
            throw new Error(index === previous ? `Duplicate XLSX row index: ${index}` : `XLSX row order is invalid at row ${index}`);
        }
        previous = index;
        return { element, index };
    });
}
export function resolveXlsxCells(row, rowIndex, namespaceUri) {
    let previousColumn = 0;
    return childOoxmlElements(row, namespaceUri, 'c').map((element) => {
        const raw = getOoxmlAttribute(element, undefined, 'r');
        const reference = raw === undefined
            ? { column: previousColumn + 1, row: rowIndex }
            : parseXlsxCellReference(raw);
        if (reference.row !== rowIndex) {
            throw new Error(`XLSX cell ${formatXlsxCellReference(reference)} is stored in row ${rowIndex}`);
        }
        if (reference.column <= previousColumn) {
            const address = formatXlsxCellReference(reference);
            throw new Error(reference.column === previousColumn
                ? `Duplicate XLSX cell address: ${address}`
                : `XLSX cell order is invalid at ${address}`);
        }
        previousColumn = reference.column;
        return { element, reference, address: formatXlsxCellReference(reference) };
    });
}
export function ensureXlsxRow(sheetData, namespaceUri, rowIndex) {
    if (!Number.isSafeInteger(rowIndex) || rowIndex < 1 || rowIndex > MAX_XLSX_ROW) {
        throw new RangeError(`XLSX row index is outside 1:${MAX_XLSX_ROW}: ${rowIndex}`);
    }
    const rows = resolveXlsxRows(sheetData, namespaceUri);
    const existing = rows.find(({ index }) => index === rowIndex);
    if (existing)
        return existing.element;
    const row = ooxmlElement(ooxmlName(sheetData.name.prefix, 'row', namespaceUri), [{ name: ooxmlName('', 'r', ''), value: String(rowIndex) }]);
    const next = rows.find(({ index }) => index > rowIndex)?.element;
    const insertion = next ? sheetData.children.indexOf(next) : sheetData.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri && node.name.localName !== 'row');
    sheetData.children.splice(insertion >= 0 ? insertion : sheetData.children.length, 0, row);
    return row;
}
export function ensureXlsxCell(row, namespaceUri, reference) {
    const address = formatXlsxCellReference(reference);
    const cells = resolveXlsxCells(row, reference.row, namespaceUri);
    const existing = cells.find(({ reference: candidate }) => candidate.column === reference.column);
    if (existing)
        return existing.element;
    const cell = ooxmlElement(ooxmlName(row.name.prefix, 'c', namespaceUri), [{ name: ooxmlName('', 'r', ''), value: address }]);
    const next = cells.find(({ reference: candidate }) => candidate.column > reference.column)?.element;
    const insertion = next ? row.children.indexOf(next) : row.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri && node.name.localName !== 'c');
    row.children.splice(insertion >= 0 ? insertion : row.children.length, 0, cell);
    return cell;
}
export function updateXlsxWorksheetDimension(root, sheetData, namespaceUri, active) {
    let minColumn = Number.MAX_SAFE_INTEGER;
    let minRow = Number.MAX_SAFE_INTEGER;
    let maxColumn = 0;
    let maxRow = 0;
    for (const { element: row, index: rowIndex } of resolveXlsxRows(active?.data ?? sheetData, namespaceUri)) {
        for (const { reference } of resolveXlsxCells(row, rowIndex, namespaceUri)) {
            minColumn = Math.min(minColumn, reference.column);
            minRow = Math.min(minRow, reference.row);
            maxColumn = Math.max(maxColumn, reference.column);
            maxRow = Math.max(maxRow, reference.row);
        }
    }
    const mergeCells = findOoxmlElements(active?.root ?? root, namespaceUri, 'mergeCells');
    if (mergeCells.length > 1)
        throw new Error('XLSX worksheet contains multiple semantic mergeCells elements');
    for (const mergeCell of mergeCells[0]
        ? childOoxmlElements(mergeCells[0], namespaceUri, 'mergeCell')
        : []) {
        const raw = getOoxmlAttribute(mergeCell, undefined, 'ref');
        if (!raw)
            throw new Error('XLSX mergeCell ref is required');
        const range = parseXlsxCellRangeReference(raw);
        minColumn = Math.min(minColumn, range.start.column);
        minRow = Math.min(minRow, range.start.row);
        maxColumn = Math.max(maxColumn, range.end.column);
        maxRow = Math.max(maxRow, range.end.row);
    }
    const start = maxColumn === 0 ? 'A1' : formatXlsxCellReference({ column: minColumn, row: minRow });
    const end = maxColumn === 0 ? start : formatXlsxCellReference({ column: maxColumn, row: maxRow });
    const dimensions = findOoxmlElements(active?.root ?? root, namespaceUri, 'dimension');
    if (dimensions.length > 1)
        throw new Error('XLSX worksheet contains multiple semantic dimension elements');
    let dimension = active ? active.original(dimensions[0]) : dimensions[0];
    if (!dimension) {
        dimension = ooxmlElement(ooxmlName(root.name.prefix, 'dimension', namespaceUri));
        const order = xlsxWorksheetChildOrder('dimension');
        // sheetData may live in mc:Choice while cols or sheetViews precede
        // that choice. Insert by the active grammar order, retaining the
        // physical parent of the first successor (and the untouched fallback).
        const following = active?.root.children.find(node => node.kind === 'element'
            && node.name.namespaceUri === namespaceUri
            && xlsxWorksheetChildOrder(node.name.localName) > order);
        const anchor = following ? active.original(following) : sheetData;
        const semanticParent = findElementParent(root, anchor) ?? root;
        let insertion = semanticParent.children.findIndex((node) => node.kind === 'element'
            && node.name.namespaceUri === namespaceUri
            && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
        if (insertion < 0 && semanticParent !== root)
            insertion = semanticParent.children.indexOf(anchor);
        semanticParent.children.splice(insertion >= 0 ? insertion : semanticParent.children.length, 0, dimension);
    }
    setOoxmlAttribute(dimension, ooxmlName('', 'ref', ''), start === end ? start : `${start}:${end}`);
}
function findElementParent(root, target) {
    for (const child of childOoxmlElements(root)) {
        if (child === target)
            return root;
        const nested = findElementParent(child, target);
        if (nested)
            return nested;
    }
    return undefined;
}
export function xlsxCellHasNoSemanticContent(cell) {
    const hasSemanticAttribute = cell.attributes.some(({ name, value }) => {
        if (name.namespaceUri === 'http://www.w3.org/2000/xmlns/' || name.localName === 'r')
            return false;
        if (name.localName === 'ph')
            return isTrue(value);
        if (name.localName === 'cm' || name.localName === 'vm')
            return true;
        if (name.localName === 's')
            return Number(value) !== 0;
        return true;
    });
    return !hasSemanticAttribute && childOoxmlElements(cell).length === 0;
}
export function xlsxRowHasNoSemanticContent(row) {
    const hasSemanticAttribute = row.attributes.some(({ name, value }) => {
        if (name.namespaceUri === 'http://www.w3.org/2000/xmlns/' || name.localName === 'r' || name.localName === 'spans')
            return false;
        if (['customFormat', 'hidden', 'customHeight', 'collapsed', 'thickTop', 'thickBot', 'ph'].includes(name.localName)) {
            return isTrue(value);
        }
        if (name.localName === 's' || name.localName === 'outlineLevel')
            return Number(value) !== 0;
        return true;
    });
    return !hasSemanticAttribute && childOoxmlElements(row).length === 0;
}
function parseRowIndex(raw) {
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX row index is invalid: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value < 1 || value > MAX_XLSX_ROW) {
        throw new Error(`XLSX row index is outside 1:${MAX_XLSX_ROW}: ${raw}`);
    }
    return value;
}
function isTrue(value) {
    return value === '1' || value === 'true' || value === 'on';
}

// Removal must not renumber the next implicit coordinate. Its predecessor
// may be the only reason that <row> or <c> originally acquired its address.
export function pruneEmptyCell(sheetData, row, cell, reference, namespace) {
    const drop = (parent, node, name, address) => {
        const index = parent.children.indexOf(node);
        if (index < 0) return;
        parent.children.splice(index, 1);
        const next = parent.children.slice(index).find(child => child.kind === 'element'
            && child.name.namespaceUri === namespace && child.name.localName === name);
        if (next && getOoxmlAttribute(next, undefined, 'r') === undefined)
            setOoxmlAttribute(next, ooxmlName('', 'r', ''), address());
    };
    if (xlsxCellHasNoSemanticContent(cell))
        drop(row, cell, 'c', () => formatXlsxCellReference({...reference, column:reference.column + 1}));
    if (xlsxRowHasNoSemanticContent(row))
        drop(sheetData, row, 'row', () => String(reference.row + 1));
}
