import { numeric, object, records } from './office-ribbon.js';
import type { Caption, Fields, OfficeOption, OfficeTools } from './office-ribbon.js';
import type { WordSelection } from './office-workbench.js';

const marginSides = [
  ['top', ['上边距（pt）', 'Top margin (pt)']], ['right', ['右边距（pt）', 'Right margin (pt)']],
  ['bottom', ['下边距（pt）', 'Bottom margin (pt)']], ['left', ['左边距（pt）', 'Left margin (pt)']],
] as const;
const directions: readonly OfficeOption[] = [
  ['lrTb', ['横向', 'Horizontal']], ['tbRl', ['纵向', 'Vertical']],
  ['tbRlV', ['纵向直立', 'Vertical upright']], ['btLr', ['纵向反转', 'Vertical reversed']],
];
const outerStyles: readonly OfficeOption[] = [
  ['single', ['单线', 'Single']], ['double', ['双线', 'Double']], ['thick', ['粗线', 'Thick']],
  ['dotted', ['点线', 'Dotted']], ['dashed', ['虚线', 'Dashed']], ['nil', ['无外边框', 'No outside border']],
];

export const wordTableSeparators: readonly OfficeOption[] = [
  ['tab', ['制表符', 'Tabs']], ['comma', ['逗号', 'Commas']], ['paragraph', ['段落', 'Paragraphs']],
];
export const wordSortFields = [
  { id: 'order', label: ['顺序', 'Order'] as Caption, options: [
    ['ascending', ['升序', 'Ascending']], ['descending', ['降序', 'Descending']],
  ] as readonly OfficeOption[] },
  { id: 'dataType', label: ['数据类型', 'Data type'] as Caption, options: [
    ['text', ['文本', 'Text']], ['number', ['数字', 'Numbers']],
  ] as readonly OfficeOption[] },
];

function cellStructureActions(target: WordSelection) {
  const tableId = target.table?.id;
  const rowId = target.row?.id;
  const cellId = target.cell?.id;
  return [
    [['上方插入行', 'Insert row above'], 'rows-2', tableId && rowId
      ? { kind: 'word.insertTableRow', tableId, referenceRowId: rowId, position: 'before' } : undefined],
    [['下方插入行', 'Insert row below'], 'rows-3', tableId && rowId
      ? { kind: 'word.insertTableRow', tableId, referenceRowId: rowId, position: 'after' } : undefined],
    [['删除行', 'Delete row'], 'trash-2', tableId && rowId ? { kind: 'word.deleteTableRow', tableId, rowId } : undefined],
    [['左侧插入列', 'Insert column left'], 'columns-2', tableId && cellId
      ? { kind: 'word.insertTableColumn', tableId, referenceCellId: cellId, gridOffset: 0 } : undefined],
    [['右侧插入列', 'Insert column right'], 'columns-3', tableId && cellId
      ? { kind: 'word.insertTableColumn', tableId, referenceCellId: cellId, gridOffset: Math.max(1, numeric(target.cell?.colSpan)) } : undefined],
    [['删除列', 'Delete column'], 'trash-2', tableId && cellId ? { kind: 'word.deleteTableColumn', tableId, cellId } : undefined],
  ] as const;
}

export function wordTableContextActions(tools: OfficeTools, target: WordSelection) {
  return cellStructureActions(target).filter(([, , command]) => command)
    .map(([caption, glyph, command]) => tools.item(caption, command, glyph));
}

export function wordTableRibbon(tools: OfficeTools, target: WordSelection, trackChanges: boolean) {
  const table = target.table;
  if (!table) return;
  const tableId = table.id;
  const rowId = target.row?.id;
  const cellId = target.cell?.id;
  const cellCommand = (properties: Fields) => ({ kind: 'word.setTableCellProperties', tableId, cellId, properties });
  const split = { kind: 'word.splitTableCell', tableId, cellId };
  const merged = numeric(target.cell?.colSpan) > 1 || target.cell?.verticalMerge === 'restart';
  const margins = object(target.cell?.margins);
  const currentFill = String(object(target.cell?.shading).fill ?? '');
  const fill = /^#[0-9a-f]{6}$/iu.test(currentFill) ? currentFill : '#ffffff';
  const rows = records(table.rows);
  const layout = !trackChanges;
  const tableCommand = (kind: string, values: Fields = {}) => ({ kind: 'word.' + kind, tableId, ...values });
  const range = target.cellRange;
  const matchingRow = (id: unknown) => rows.find(row => records(row.cells).some(cell => cell.id === id));
  const firstRow = range && matchingRow(range.startCellId);
  const lastRow = range && matchingRow(range.endCellId);
  const bounds = (id: unknown) => records(matchingRow(id)?.cells).find(cell => cell.id === id);
  const firstColumn = bounds(range?.startCellId ?? cellId);
  const lastColumn = bounds(range?.endCellId ?? cellId);
  const left = Math.min(numeric(firstColumn?.gridColumnIndex), numeric(lastColumn?.gridColumnIndex));
  const right = Math.max(numeric(firstColumn?.gridColumnIndex) + Math.max(1, numeric(firstColumn?.colSpan)),
    numeric(lastColumn?.gridColumnIndex) + Math.max(1, numeric(lastColumn?.colSpan)));
  const currentOuter = object(object(table.borders).top);
  const authoredOuter = String(currentOuter.style ?? '');
  const borderStyle = outerStyles.some(([id]) => id === authoredOuter) ? authoredOuter : 'single';
  const borderColor = /^#[0-9a-f]{6}$/iu.test(String(currentOuter.color)) ? String(currentOuter.color) : '#405A73';
  const structures = cellStructureActions(target).map(([caption, glyph, command]) => tools.command(caption, glyph, command));
  return { ...tools.tab('table', ['表格工具', 'Table tools'],
    tools.group(['行和列', 'Rows and columns'], tools.rows(structures.slice(0, 3), structures.slice(3))),
    tools.group(['表格布局', 'Table layout'], tools.command(['重复标题行', 'Repeat header row'], 'heading',
      rowId ? { kind: 'word.setTableRowProperties', tableId, rowId, properties: { repeatHeader: !target.row?.repeatHeader } } : undefined,
      { pressed: Boolean(target.row?.repeatHeader) }),
      tools.command(['合并单元格', 'Merge cells'], 'combine', target.cellRange && !trackChanges
        ? { kind: 'word.mergeTableCells', tableId, ...target.cellRange } : undefined),
      merged ? tools.command(['拆分单元格', 'Split cell'], 'split', cellId && !trackChanges ? split : undefined)
        : tools.form(['拆分单元格', 'Split cell'], 'split', [
          { id: 'rows', label: ['拆分为几行', 'Split into rows'], type: 'number', value: '1' },
          { id: 'columns', label: ['拆分为几列', 'Split into columns'], type: 'number', value: '2' },
        ], cellId && !trackChanges ? fields => ({ ...split, rows: Number(fields.rows), columns: Number(fields.columns) }) : undefined)),
    tools.group(['尺寸和分页', 'Size and pagination'], tools.rows([
      tools.command(['拆分表格', 'Split table'], 'table-columns-split', layout && rowId && rows[0]?.id !== rowId
        ? tableCommand('splitTable', { rowId }) : undefined),
      tools.command(['允许行跨页', 'Allow row to break across pages'], 'wrap-text', rowId
        ? tableCommand('setTableRowProperties', { rowId, properties: { cantSplit: target.row?.cantSplit !== true } }) : undefined,
        { pressed: target.row?.cantSplit !== true }),
      tools.menu(['自动调整', 'AutoFit'], 'move-horizontal', layout ? [
        tools.item(['根据内容调整', 'AutoFit contents'], tableCommand('autoFitTable', { mode: 'contents' })),
        tools.item(['根据窗口调整', 'AutoFit window'], tableCommand('autoFitTable', { mode: 'window' })),
      ] : []),
    ], [
      tools.command(['平均分布行', 'Distribute rows'], 'align-vertical-space-around', layout && firstRow && lastRow && firstRow !== lastRow
        ? tableCommand('distributeTableRows', { startRowId: firstRow.id, endRowId: lastRow.id, measuredRows: target.tableMetrics?.rows }) : undefined),
      tools.command(['平均分布列', 'Distribute columns'], 'align-horizontal-space-around', layout && firstColumn && lastColumn && right - left > 1
        ? tableCommand('distributeTableColumns', { startCellId: firstColumn.id, endCellId: lastColumn.id, measuredColumns: target.tableMetrics?.columns }) : undefined),
      tools.form(['表格外边框', 'Outside table borders'], 'square', [
        { id: 'style', label: ['线型', 'Line style'], value: borderStyle, options: outerStyles },
        { id: 'size', label: ['线宽（pt）', 'Line width (pt)'], type: 'number', value: String(numeric(currentOuter.size) || .75) },
        { id: 'color', label: ['边框颜色', 'Border color'], type: 'color', value: borderColor },
      ], layout ? fields => tableCommand('setTableOuterBorders', { border: { style: fields.style, size: Number(fields.size), color: fields.color } }) : undefined),
    ])),
    tools.group(['单元格', 'Cell'],
      tools.form(['单元格边距', 'Cell margins'], 'box-select', marginSides.map(([id, label]) => ({
        id, label: label as Caption, type: 'number', value: String(numeric(margins[id])),
      })), cellId ? fields => cellCommand({ margins: Object.fromEntries(marginSides.map(([id]) => [id, Number(fields[id])])) }) : undefined),
      tools.form(['单元格底纹', 'Cell shading'], 'paint-bucket', [
        { id: 'color', label: ['底纹颜色', 'Shading color'], type: 'color', value: fill },
      ], cellId ? fields => cellCommand({ shading: { pattern: 'clear', fill: fields.color } }) : undefined),
      tools.select(['单元格文字方向', 'Cell text direction'], String(target.cell?.textDirection ?? 'lrTb'), directions, cellId ? value => {
        tools.app.act(() => tools.dispatch(cellCommand({ textDirection: value })));
      } : undefined)),
    tools.group(['表格数据', 'Table data'], tools.form(['按列排序', 'Sort table by column'], 'arrow-down-up', [
      { id: 'column', label: ['排序列', 'Sort column'], type: 'number', value: String(numeric(target.cell?.gridColumnIndex) + 1) },
      ...wordSortFields,
    ], layout ? fields => tableCommand('sortTableRows', { column: Number(fields.column) - 1, order: fields.order, dataType: fields.dataType }) : undefined),
    tools.form(['表格转换成文本', 'Convert table to text'], 'table-2', [
      { id: 'separator', label: ['分隔方式', 'Separator'], options: wordTableSeparators },
    ], layout ? fields => tableCommand('convertTableToText', { separator: fields.separator }) : undefined)),
  ), contextual: true };
}
