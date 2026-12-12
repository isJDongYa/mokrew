import { numeric, object, records } from './office-ribbon.js';
import { button, element, field, input } from './dom.js';
import type { Caption, Fields, OfficeOption, OfficeTools } from './office-ribbon.js';
import type { WordSelection } from './office-workbench.js';
import type { WordTableBorderMode } from './word-table-border-tool.js';
import { openWordTableBorderPanel, type WordPreviewTableBorder } from './word-table-border-panel.js';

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

export function wordInsertTablePicker(tools: OfficeTools, plan?: (rows: number, columns: number) => Fields) {
  const trigger = tools.action(['表格', 'Table'], 'table-2', anchor => {
    if (!plan) return;
    const panel = element('div', 'menu word-table-picker');
    const insertLabel = tools.label(['插入表格', 'Insert table']);
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', insertLabel);
    const caption = element('output', 'word-table-picker-size');
    caption.setAttribute('aria-live', 'polite');
    const grid = element('div', 'word-table-picker-grid');
    grid.setAttribute('role', 'grid');
    grid.setAttribute('aria-label', insertLabel);
    const rows = 8, columns = 10;
    const cells: HTMLButtonElement[][] = [];
    const describe = (row: number, column: number) => tools.label([
      row + ' 行 × ' + column + ' 列', row + ' rows × ' + column + ' columns',
    ]);
    const insert = (rows: number, columns: number) => {
      tools.app.popups.close();
      tools.app.act(() => tools.dispatch(plan(rows, columns)));
    };
    function preview(row: number, column: number) {
      caption.textContent = describe(row + 1, column + 1);
      cells.forEach((line, r) => line.forEach((cell, c) => {
        cell.toggleAttribute('data-preview', r <= row && c <= column);
        cell.tabIndex = row === r && column === c ? 0 : -1;
      }));
    }
    for (let r = 0; r < rows; r++) {
      const row = element('div', 'word-table-picker-row');
      row.setAttribute('role', 'row');
      const line: HTMLButtonElement[] = [];
      for (let c = 0; c < columns; c++) {
        const cell = element('button', 'word-table-picker-cell');
        cell.type = 'button';
        cell.setAttribute('aria-label', describe(r + 1, c + 1));
        cell.addEventListener('click', () => insert(r + 1, c + 1));
        cell.setAttribute('role', 'gridcell');
        cell.addEventListener('pointerenter', () => preview(r, c));
        cell.addEventListener('focus', () => preview(r, c));
        cell.addEventListener('keydown', event => {
          if (event.isComposing) return;
          if (event.key === 'Enter' || event.key === ' ') {
            event.preventDefault();
            event.stopPropagation();
            cell.click();
            return;
          }
          const directions: Record<string, [number, number]> = {
            ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1],
          };
          const direction = directions[event.key];
          if (!direction) return;
          event.preventDefault();
          event.stopPropagation();
          const targetRow = Math.max(0, Math.min(rows - 1, r + direction[0]));
          const targetColumn = Math.max(0, Math.min(columns - 1, c + direction[1]));
          cells[targetRow]?.[targetColumn]?.focus();
        });
        line.push(cell);
        row.append(cell);
      }
      cells.push(line);
      grid.append(row);
    }
    const more = button(tools.label(['更多行列', 'More rows and columns']), () => {
      const form = element('form', 'word-table-dimensions');
      const dimensions = ([
        [tools.label(['行数', 'Rows']), '1000'],
        [tools.label(['列数', 'Columns']), '63'],
      ] as const).map(([label, maximum]) => {
        const control = input(label, '3', 'number');
        control.placeholder = '';
        control.min = '1';
        control.max = maximum;
        control.required = true;
        form.append(field(label, control));
        return control;
      });
      const confirm = element('button', 'primary-button', tools.app.tr('confirm'));
      confirm.type = 'submit';
      form.append(confirm);
      form.addEventListener('submit', event => {
        event.preventDefault();
        insert(dimensions[0]!.valueAsNumber, dimensions[1]!.valueAsNumber);
      });
      panel.dataset.customDimensions = '';
      panel.replaceChildren(form);
      dimensions[0]!.focus({ preventScroll: true });
    }, undefined, 'word-table-picker-more');
    panel.append(caption, grid, more);
    tools.app.popups.open(anchor.getBoundingClientRect(), panel);
    cells[0]?.[0]?.focus();
  }, { disabled: !plan });
  trigger.setAttribute('aria-haspopup', 'dialog');
  return trigger;
}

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

export function wordTableMergeTarget(target: WordSelection) {
  const range = target.cellRange;
  const tableId = target.table?.id;
  if (!range || !tableId || range.startCellId === range.endCellId) return;
  const grid = records(target.table?.rows).map(row => records(row.cells).map(cell => {
    const start = numeric(cell.gridColumnIndex);
    return { cell, start, end: start + Math.max(1, numeric(cell.colSpan)) };
  }));
  const rowOf = (id: string) => grid.findIndex(row => row.some(item => item.cell.id === id));
  const firstRow = rowOf(range.startCellId), lastRow = rowOf(range.endCellId);
  const first = grid[firstRow]?.find(item => item.cell.id === range.startCellId);
  const last = grid[lastRow]?.find(item => item.cell.id === range.endCellId);
  if (!first || !last) return;
  const top = Math.min(firstRow, lastRow), bottom = Math.max(firstRow, lastRow);
  const left = Math.min(first.start, last.start), right = Math.max(first.end, last.end);
  const rows = grid.slice(top, bottom + 1).map(row => row.filter(item => item.start < right && left < item.end));
  if (rows.some(row => row[0]?.start !== left || row.at(-1)?.end !== right
    || row.reduce((width, item) => width + item.end - item.start, 0) !== right - left)) return;
  const head = rows[0]!;
  if (head.some(item => item.cell.verticalMerge === 'continue')) return;
  const tail = rows.at(-1)!;
  if (grid[bottom + 1]?.some(item => item.cell.verticalMerge === 'continue' && tail.some(prior =>
    prior.start === item.start && prior.end === item.end && ['continue', 'restart'].includes(String(prior.cell.verticalMerge))))) return;
  const primary = head[0]?.cell.id;
  if (typeof primary === 'string') return { primary, command: { kind: 'word.mergeTableCells', tableId, ...range } };
}

export function wordTableSelectionToolbar(tools: OfficeTools, target: WordSelection, word: Fields,
  preview: WordPreviewTableBorder): HTMLElement | undefined {
  const table = target.table;
  if (!table || !target.cellRange) return;
  const tableId = table.id;
  const toolbar = element('div', 'word-selection-toolbar word-table-selection-toolbar');
  toolbar.setAttribute('role', 'toolbar');
  toolbar.setAttribute('aria-label', tools.label(['表格快捷工具', 'Table quick tools']));
  toolbar.addEventListener('pointerdown', event => event.preventDefault());
  const styles = records(word.styles).filter(style => style.type === 'table' && typeof style.id === 'string');
  const merge = tools.command(['合并单元格', 'Merge cells'], 'combine', wordTableMergeTarget(target)?.command, { compact: true });
  merge.dataset.hint = tools.label(merge.disabled ? ['请选择完整的矩形区域', 'Select a complete rectangular range'] : ['合并单元格', 'Merge cells']);
  toolbar.append(tools.menu(['表格样式', 'Table style'], 'table-properties', styles.map(style => ({
    label: String(style.name ?? style.id), checked: table.styleId === style.id,
    run: () => tools.app.act(() => tools.dispatch({ kind: 'word.setTableProperties', tableId, properties: { styleId: style.id } })),
  })), true, 'position'),
  tools.action(['表格边框', 'Table borders'], 'square', anchor => openWordTableBorderPanel(tools, anchor, table, preview),
    { compact: true }), merge);
  return toolbar;
}

export function wordTableRibbon(tools: OfficeTools, target: WordSelection, readOnly: boolean,
  drawing?: { mode?: WordTableBorderMode; toggle: (mode: WordTableBorderMode) => void; preview: WordPreviewTableBorder }) {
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
  const layout = !readOnly;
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
  const merge = tools.command(['合并单元格', 'Merge cells'], 'combine', readOnly ? undefined : wordTableMergeTarget(target)?.command);
  if (merge.disabled) merge.title = tools.label(readOnly ? ['当前文档不允许合并单元格', 'This document does not allow merging cells']
    : ['请选择完整的矩形区域', 'Select a complete rectangular range']);
  return { ...tools.tab('table', ['表格工具', 'Table tools'],
    tools.group(['行和列', 'Rows and columns'], tools.rows(structures.slice(0, 3), structures.slice(3))),
    tools.group(['表格布局', 'Table layout'], tools.command(['重复标题行', 'Repeat header row'], 'heading',
      rowId ? { kind: 'word.setTableRowProperties', tableId, rowId, properties: { repeatHeader: !target.row?.repeatHeader } } : undefined,
      { pressed: Boolean(target.row?.repeatHeader) }),
      merge,
      merged ? tools.command(['拆分单元格', 'Split cell'], 'split', cellId && !readOnly ? split : undefined)
        : tools.form(['拆分单元格', 'Split cell'], 'split', [
          { id: 'rows', label: ['拆分为几行', 'Split into rows'], type: 'number', value: '1' },
          { id: 'columns', label: ['拆分为几列', 'Split into columns'], type: 'number', value: '2' },
        ], cellId && !readOnly ? fields => ({ ...split, rows: Number(fields.rows), columns: Number(fields.columns) }) : undefined)),
    tools.group(['边框工具', 'Border tools'],
      tools.action(['绘制边框', 'Draw border'], 'pencil-line', () => drawing?.toggle('draw'),
        { disabled: readOnly || !drawing, pressed: drawing?.mode === 'draw' }),
      tools.action(['擦除边框', 'Erase border'], 'eraser', () => drawing?.toggle('erase'),
        { disabled: readOnly || !drawing, pressed: drawing?.mode === 'erase' }),
      tools.action(['表格边框面板', 'Table borders panel'], 'square', anchor => {
        if (drawing) openWordTableBorderPanel(tools, anchor, table, drawing.preview);
      }, { disabled: readOnly || !drawing })),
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
