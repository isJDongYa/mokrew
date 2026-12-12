// @ts-nocheck
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordTableRowGrid, wordTableCellSpan } from '../../wordTableGrid.js';
import { cloneOoxmlNode } from './wordDocumentEditor.part03.js';
import { requireParagraph, requireTableCellPosition, requireTableRowIndex, tableRows } from './wordDocumentEditor.part04.js';
import { createParagraph } from './wordDocumentEditor.part05.js';
import { insertWordPropertyChild, setWordTableProperties, setWordTableRowProperties } from './wordDocumentEditor.part06.js';
import { ensureWordTableGrid, setTableCellVerticalMerge, tableCellVerticalMerge } from './wordDocumentEditor.part07.js';
import { directWordChild, ensureWordChild, findParent, insertAfter, isWord,
  assertGridSize, deterministicWordIdentifier, pointsToTwips, removeDirectWordChild, removeNode, visit, wordAttribute, wordElement, wordName } from './wordDocumentEditor.part09.js';

const commands = new Set(['word.splitTable', 'word.distributeTableRows', 'word.distributeTableColumns',
  'word.resizeTableColumn', 'word.resizeTable', 'word.moveTable', 'word.reorderTableBand', 'word.autoFitTable',
  'word.setTableOuterBorders', 'word.setTableBorderEdge']);
export const isWordTableLayoutEdit = command => commands.has(command.kind);

export function writeWordTableLayoutEdit(context, table, command) {
  switch (command.kind) {
    case 'word.splitTable': return splitTable(context, table, command.rowId);
    case 'word.distributeTableRows': return distributeRows(context, table, command);
    case 'word.distributeTableColumns': return distributeColumns(context, table, command);
    case 'word.resizeTableColumn': return resizeColumn(context, table, command);
    case 'word.resizeTable': return resizeTable(context, table, command);
    case 'word.moveTable': return moveTable(context, table, command.paragraphId ?? command.afterParagraphId,
      command.position ?? 'after', command.floatingPosition);
    case 'word.reorderTableBand': return reorderTableBand(context, table, command);
    case 'word.autoFitTable': return autoFit(context, table, command.mode);
    case 'word.setTableOuterBorders': return outerBorders(context, table, command.border);
    case 'word.setTableBorderEdge': return outerBorders(context, table, command.border, [command.edge]);
  }
}

const tableBandBoundaries = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'permStart', 'permEnd',
  'sdt', 'ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
  'fldSimple', 'fldChar', 'instrText']);
const uniqueBandElements = new Set(['drawing', 'pict', 'object', 'footnoteReference', 'endnoteReference', 'commentReference', 'id']);

function reorderTableBand(context, table, { axis, fromId, toId, position, copy = false }) {
  if (!['row', 'column'].includes(axis) || !['before', 'after'].includes(position)
    || typeof fromId !== 'string' || typeof toId !== 'string' || typeof copy !== 'boolean') {
    throw new TypeError('Invalid DOCX table band operation');
  }
  const grid = directWordChild(table, 'tblGrid');
  const columns = grid ? childOoxmlElements(grid).filter(node => isWord(node, 'gridCol')) : [];
  const rows = tableRows(table);
  const cells = rows.map(row => wordTableRowGrid(row, columns.length));
  if (!columns.length || !rows.length || cells.some(row => row.before || row.after || row.cells.length !== columns.length
    || row.cells.some(cell => wordTableCellSpan(cell) !== 1 || tableCellVerticalMerge(cell) !== 'none'))) {
    throw new Error('此表格含有合并或不规则单元格，无法拖动重排行列。');
  }
  let hasBoundaries = false;
  visit(table, node => { if (tableBandBoundaries.has(node.name.localName)) hasBoundaries = true });
  if (hasBoundaries) throw new Error('此表格含有需要保持位置的域或范围标记，无法拖动重排行列。');
  const byRow = axis === 'row';
  const find = id => byRow ? requireTableRowIndex(table, id) : requireTableCellPosition(table, id).gridColumnIndex;
  const source = find(fromId);
  const target = find(toId);
  const insertion = target + Number(position === 'after');
  if (!copy && (insertion === source || insertion === source + 1)) return;
  assertGridSize(rows.length + Number(copy && byRow), columns.length + Number(copy && !byRow));
  if (byRow) {
    const repeated = rows.findLastIndex(row => {
      const properties = directWordChild(row, 'trPr');
      const header = properties && directWordChild(properties, 'tblHeader');
      return header && !['0', 'false', 'off'].includes(readValue(header, 'val'));
    });
    if (source <= repeated || insertion <= repeated) throw new Error('重复表头需要保留在表格顶部。');
  }
  const groups = byRow ? [{ parent: table, items: rows }] : [
    { parent: grid, items: columns }, ...rows.map((parent, index) => ({ parent, items: cells[index].cells })),
  ];
  const duplicate = copy ? copyTableBandNodes(context, groups.map(group => group.items[source]), fromId, toId) : undefined;
  for (const [index, { parent, items }] of groups.entries()) {
    const node = duplicate?.[index] ?? items[source];
    if (!copy) removeNode(parent, node);
    if (position === 'before') parent.children.splice(parent.children.indexOf(items[target]), 0, node);
    else insertAfter(parent, items[target], node);
  }
  if (!byRow && copy) {
    const properties = directWordChild(table, 'tblPr');
    const width = properties && directWordChild(properties, 'tblW');
    const current = Number(readValue(width, 'w'));
    const added = Number(readValue(columns[source], 'w'));
    if (readValue(width, 'type') === 'dxa' && positiveTwips(current) && positiveTwips(added)) {
      setOoxmlAttribute(width, wordName(context, 'w'), String(current + added));
    }
  }
}

function copyTableBandNodes(context, items, from, to) {
  const identities = {
    paragraph: ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010),
    text: ooxmlName('w14', 'textId', OOXML_NAMESPACE.word2010),
    structure: ooxmlName('eink', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers),
  };
  const used = new Set();
  visit(context.root, node => {
    for (const name of Object.values(identities)) {
      const value = getOoxmlAttribute(node, name.namespaceUri, name.localName);
      if (value) used.add(value.toUpperCase());
    }
  });
  let index = 0;
  const identity = length => {
    let value;
    do {
      value = deterministicWordIdentifier(context.partPath, 'table-band-copy', from + '/' + to + '/' + index++, length, 0).toUpperCase();
    } while (used.has(value));
    used.add(value);
    return value;
  };
  return items.map(item => {
    const node = cloneOoxmlNode(item);
    const assign = copy => {
      if (uniqueBandElements.has(copy.name.localName)) throw new Error('此行或列含有带独立标识的对象，无法复制。');
      if (isWord(copy, 'p')) {
        setOoxmlAttribute(copy, identities.paragraph, identity(8));
        setOoxmlAttribute(copy, identities.text, undefined);
      } else if (['tbl', 'tr', 'tc'].includes(copy.name.localName) && copy.name.namespaceUri === context.wordNamespace) {
        setOoxmlAttribute(copy, identities.structure, identity(32).toLowerCase());
      }
    };
    assign(node);
    visit(node, assign);
    return node;
  });
}

function moveTable(context, table, paragraphId, position, placement) {
  const parent = findParent(context.root, table);
  const floating = directWordChild(directWordChild(table, 'tblPr') ?? table, 'tblpPr');
  if (placement !== undefined) {
    if (parent !== context.body || !floating || !placement || paragraphId !== undefined) {
      throw new Error('Place a floating table at a position on the same body page');
    }
    const x = pointsToTwips(placement.x), y = pointsToTwips(placement.y);
    for (const [offset, axis, coordinate] of [
      [x, 'horzAnchor', 'tblpX'], [y, 'vertAnchor', 'tblpY'],
    ]) {
      setOoxmlAttribute(floating, wordName(context, axis), 'page');
      setOoxmlAttribute(floating, wordName(context, coordinate), String(offset));
      setOoxmlAttribute(floating, wordName(context, coordinate + 'Spec'), undefined);
    }
    return;
  }
  const paragraph = requireParagraph(context, paragraphId);
  const nested = parent && isWord(parent, 'tc');
  if (!parent || (!nested && parent !== context.body) || findParent(context.root, paragraph) !== parent
    || floating) {
    throw new Error('Move an inline table to a paragraph in the same body or table cell');
  }
  if (position !== 'before' && position !== 'after') throw new TypeError('Invalid DOCX table position');
  const blocks = childOoxmlElements(parent);
  const from = blocks.indexOf(table), to = blocks.indexOf(paragraph);
  if (!nested && blocks.slice(Math.min(from, to), Math.max(from, to) + 1)
    .some(node => isWord(node, 'p') && directWordChild(directWordChild(node, 'pPr') ?? node, 'sectPr'))) {
    throw new Error('A table cannot be dragged across a section boundary');
  }
  if (blocks[to + (position === 'after' ? 1 : -1)] === table) return;
  removeNode(parent, table);
  if (position === 'before') parent.children.splice(parent.children.indexOf(paragraph), 0, table);
  else insertAfter(parent, paragraph, table);
  if (nested && childOoxmlElements(parent).at(-1) === table) parent.children.push(createParagraph(context, []));
}

function resizeTable(context, table, { measuredColumns, measuredRows, widthScale, heightScale }) {
  if (![widthScale, heightScale].every(value => Number.isFinite(value) && value > 0 && value <= 100)
    || !Array.isArray(measuredColumns) || !Array.isArray(measuredRows)) throw new Error('Invalid DOCX table dimensions');
  const columns = childOoxmlElements(ensureWordTableGrid(context, table)).filter(node => isWord(node, 'gridCol'));
  const widths = measuredColumns.map(value => measurementTwips(value * widthScale));
  if (widths.length !== columns.length || widths.some(width => width === undefined)) throw new Error('Invalid DOCX table widths');
  if (widthScale !== 1) writeColumnWidths(context, table, columns, widths, 0, columns.length,
    { type: 'points', value: widths.reduce((sum, width) => sum + width, 0) / 20 });
  if (heightScale === 1) return;
  const rows = tableRows(table);
  if (measuredRows.length !== rows.length) throw new Error('Resize the full height of a single-page table');
  for (const { rowId, height } of measuredRows) {
    const index = requireTableRowIndex(table, rowId);
    if (!measurementTwips(height * heightScale)) throw new Error('Invalid DOCX row height');
    const properties = directWordChild(rows[index], 'trPr');
    const rule = readValue(properties && directWordChild(properties, 'trHeight'), 'hRule');
    setWordTableRowProperties(context, table, index, { height: height * heightScale, heightRule: rule === 'exact' ? 'exact' : 'at-least' }, false);
  }
}

function splitTable(context, table, rowId) {
  const rows = tableRows(table);
  const index = requireTableRowIndex(table, rowId);
  if (index < 1) throw new Error('Select a row below the first row to split a DOCX table');
  const parent = findParent(context.root, table);
  if (!parent) throw new Error('Cannot find the selected DOCX table');
  const properties = directWordChild(table, 'tblPr');
  const grid = ensureWordTableGrid(context, table);
  const copies = [properties, grid].filter(Boolean).map(node => cloneOoxmlNode(node));
  if (properties) removeDirectWordChild(copies[0], 'tblPrChange');
  removeDirectWordChild(copies.at(-1), 'tblGridChange');
  const first = rows[index];
  const moved = table.children.splice(table.children.indexOf(first));
  for (const cell of childOoxmlElements(first).filter(node => isWord(node, 'tc'))) {
    if (tableCellVerticalMerge(cell) === 'continue') setTableCellVerticalMerge(context, cell, 'restart');
  }
  const separator = createParagraph(context, [{ text: '' }]);
  const next = wordElement(context, 'tbl', [], [...copies, ...moved]);
  insertAfter(context.root, table, separator);
  insertAfter(context.root, separator, next);
}

function distributeRows(context, table, command) {
  const first = requireTableRowIndex(table, command.startRowId);
  const last = requireTableRowIndex(table, command.endRowId);
  const low = Math.min(first, last);
  const high = Math.max(first, last);
  if (high === low) throw new Error('Select at least two DOCX rows to distribute');
  const items = tableRows(table).slice(low, high + 1);
  const measurements = new Map(Array.isArray(command.measuredRows) ? command.measuredRows.map(entry => [entry.rowId, entry.height]) : []);
  const read = row => readValue(directWordChild(directWordChild(row, 'trPr') ?? row, 'trHeight'), 'val');
  const authored = items.map(row => directWordChild(directWordChild(row, 'trPr') ?? row, 'trHeight'));
  const heights = items.map((row, index) => {
    const known = Number(read(row));
    const exact = readValue(authored[index], 'hRule') === 'exact';
    const stableId = 'word:row:' + getOoxmlAttribute(row, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
    if (exact && positiveTwips(known)) return known;
    const measurement = measurementTwips(measurements.get(stableId));
    return measurement ?? (positiveTwips(known) ? known : undefined);
  });
  if (heights.some(height => height === undefined)) throw new Error('Select DOCX rows with measurable or authored heights');
  const height = Math.round(heights.reduce((sum, value) => sum + value, 0) / heights.length) / 20;
  const heightRule = authored.every(node => readValue(node, 'hRule') === 'exact') ? 'exact' : 'at-least';
  for (let index = low; index <= high; index += 1) setWordTableRowProperties(context, table, index, { height, heightRule }, false);
}

function distributeColumns(context, table, command) {
  const first = requireTableCellPosition(table, command.startCellId);
  const last = requireTableCellPosition(table, command.endCellId);
  const left = Math.min(first.gridColumnIndex, last.gridColumnIndex);
  const right = Math.max(first.gridColumnIndex + wordTableCellSpan(first.cell), last.gridColumnIndex + wordTableCellSpan(last.cell));
  if (right - left < 2) throw new Error('Select at least two DOCX columns to distribute');
  const grid = ensureWordTableGrid(context, table);
  const columns = childOoxmlElements(grid).filter(column => isWord(column, 'gridCol'));
  const widths = columns.map((column, index) => {
    const authored = Number(readValue(column, 'w'));
    return positiveTwips(authored) ? authored : measurementTwips(command.measuredColumns?.[index]);
  });
  if (widths.slice(left, right).some(width => width === undefined)) throw new Error('Select DOCX columns with measurable or authored widths');
  const span = right - left;
  const total = widths.slice(left, right).reduce((sum, width) => sum + width, 0);
  const mean = Math.floor(total / span);
  for (let index = left; index < right; index += 1) widths[index] = mean + Number(index - left < total % span);
  writeColumnWidths(context, table, columns, widths, left, right);
}

function resizeColumn(context, table, { column, delta, measuredColumns, growTable, edge }) {
  const grid = ensureWordTableGrid(context, table);
  const columns = childOoxmlElements(grid).filter(node => isWord(node, 'gridCol'));
  if (!Number.isSafeInteger(column) || column < 0 || column >= columns.length
    || !Number.isFinite(delta) || !Array.isArray(measuredColumns) || measuredColumns.length !== columns.length) {
    throw new TypeError('Invalid DOCX column resize');
  }
  const widths = measuredColumns.map(measurementTwips);
  const shift = Math.round(delta * 20);
  if (widths.some(width => width === undefined) || !Number.isSafeInteger(shift)) {
    throw new TypeError('Invalid DOCX column widths');
  }
  if (!shift) return;
  widths[column] += shift;
  const outer = column === columns.length - 1 || growTable === true || edge === 'start' && column === 0;
  if (!outer) widths[column + 1] -= shift;
  if (!widths.every(positiveTwips)) throw new RangeError('The DOCX columns must retain a positive width');
  writeColumnWidths(context, table, columns, widths, 0, columns.length, outer
    ? { type: 'points', value: widths.reduce((sum, width) => sum + width, 0) / 20 } : undefined);
  if (edge === 'start' && column === 0) {
    const properties = directWordChild(table, 'tblPr');
    const indent = Number(readValue(directWordChild(properties, 'tblInd'), 'w')) || 0;
    setWordTableProperties(context, table, { indent: Math.max(0, indent - shift) / 20 }, false);
  }
}

function writeColumnWidths(context, table, columns, widths, left, right, width) {
  columns.forEach((column, index) => {
    if (widths[index] !== undefined) setOoxmlAttribute(column, wordName(context, 'w'), String(widths[index]));
  });
  const changeWidth = (parent, tag, start, end) => {
    const sizes = widths.slice(start, end);
    if (sizes.length !== end - start || sizes.some(value => value === undefined)) return;
    const twips = sizes.reduce((total, value) => total + value, 0);
    const value = directWordChild(parent, tag);
    updateWidth(context, parent, tag, 'dxa', twips, value);
  };
  for (const row of tableRows(table)) {
    const shape = wordTableRowGrid(row, columns.length);
    const properties = directWordChild(row, 'trPr');
    if (shape.before && left < shape.before && properties) changeWidth(properties, 'wBefore', 0, shape.before);
    let cursor = shape.before;
    for (const cell of shape.cells) {
      const end = cursor + wordTableCellSpan(cell);
      if (cursor < right && end > left) changeWidth(ensureWordChild(context, cell, 'tcPr', 0), 'tcW', cursor, end);
      cursor = end;
    }
    if (shape.after && right > cursor && properties) changeWidth(properties, 'wAfter', cursor, cursor + shape.after);
  }
  setWordTableProperties(context, table, { layout: 'fixed', ...(width ? { width } : {}) }, false);
}

function autoFit(context, table, mode) {
  if (!['contents', 'window'].includes(mode)) throw new TypeError('Invalid DOCX AutoFit mode');
  const width = mode === 'window' ? { type: 'percent', value: 100 } : { type: 'auto' };
  setWordTableProperties(context, table, { layout: 'autofit', width }, false);
  const grid = ensureWordTableGrid(context, table);
  for (const column of childOoxmlElements(grid).filter(node => isWord(node, 'gridCol'))) {
    setOoxmlAttribute(column, wordName(context, 'w'), undefined);
  }
  for (const row of tableRows(table)) for (const cell of childOoxmlElements(row).filter(node => isWord(node, 'tc'))) {
    const properties = directWordChild(cell, 'tcPr');
    const value = properties && directWordChild(properties, 'tcW');
    if (value) updateWidth(context, properties, 'tcW', 'auto', 0, value);
  }
}

const tableBorderEdges = {
  top: ['top'], left: ['left', 'start'], bottom: ['bottom'], right: ['right', 'end'],
  insideHorizontal: ['insideH'], insideVertical: ['insideV'],
};
function outerBorders(context, table, border, edges = ['top', 'left', 'bottom', 'right']) {
  if (!border || !['single', 'double', 'thick', 'dotted', 'dashed', 'nil'].includes(border.style)) throw new TypeError('Invalid DOCX outer border style');
  if (edges.some(edge => !Object.hasOwn(tableBorderEdges, edge))) throw new TypeError('Select a valid DOCX table border');
  if (border.style !== 'nil' && (!Number.isFinite(border.size) || border.size < .25 || border.size > 12
      || typeof border.color !== 'string' || !/^#[0-9a-f]{6}$/iu.test(border.color))) throw new TypeError('Invalid DOCX outer border width or color');
  const properties = ensureWordChild(context, table, 'tblPr', 0);
  const existing = directWordChild(properties, 'tblBorders');
  const borders = existing ?? wordElement(context, 'tblBorders');
  const order = new Map([['top', 0], ['left', 1], ['start', 1], ['bottom', 2], ['right', 3], ['end', 3], ['insideH', 4], ['insideV', 5]]);
  const strict = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
  for (const edge of edges) {
    const [primary, alias] = tableBorderEdges[edge];
    const existingSide = directWordChild(borders, primary) ?? (alias && directWordChild(borders, alias));
    const name = existingSide?.name.localName ?? (strict && alias ? alias : primary);
    const attrs = [wordAttribute(context, 'val', border.style)];
    if (border.style !== 'nil') attrs.push(wordAttribute(context, 'sz', String(Math.round(border.size * 8))),
      wordAttribute(context, 'color', border.color.slice(1).toUpperCase()));
    const replacement = wordElement(context, name, attrs);
    removeDirectWordChild(borders, primary);
    if (alias) removeDirectWordChild(borders, alias);
    const after = borders.children.findIndex(node => node.kind === 'element' && (order.get(node.name.localName) ?? 99) > order.get(name));
    borders.children.splice(after < 0 ? borders.children.length : after, 0, replacement);
  }
  if (!existing) insertWordPropertyChild(context, properties, borders);
}

function updateWidth(context, parent, name, type, twips, existing) {
  const target = existing ?? wordElement(context, name);
  setOoxmlAttribute(target, wordName(context, 'type'), type);
  setOoxmlAttribute(target, wordName(context, 'w'), String(twips));
  if (!existing) insertWordPropertyChild(context, parent, target);
}
const readValue = (node, name) => node ? getOoxmlAttribute(node, node.name.namespaceUri, name) : undefined;
const positiveTwips = value => Number.isSafeInteger(value) && value > 0 && value <= 20_000_000;
const measurementTwips = point => typeof point === 'number' && positiveTwips(Math.round(point * 20)) ? Math.round(point * 20) : undefined;
