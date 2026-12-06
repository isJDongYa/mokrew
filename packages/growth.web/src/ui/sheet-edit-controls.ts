import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { element } from './dom.js';
import type { Anchor, MenuAction } from './dom.js';
import { numeric, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';
import { fontSizes, typefaces } from './office-workbench.js';
import type { SheetSelection } from './office-workbench.js';
import type { createSheetClipboard, SheetPasteMode } from './sheet-clipboard.js';

type StyleCommand = (changes: Fields | null) => Fields | undefined;
type Clipboard = ReturnType<typeof createSheetClipboard>;

const sheetFontColor = (color: string) => ({ kind: 'rgb', rgb: 'FF' + color.slice(1).toUpperCase() });

export function sheetFontControls(tools: OfficeTools, style: Fields, styleCommand: StyleCommand) {
  const dispatch = (fields: Fields | undefined) => { if (fields) tools.app.act(() => tools.dispatch(fields)) };
  return [
    tools.select(['字体', 'Font family'], stringValue(style.fontFamily), typefaces, styleCommand({}) ? value => dispatch(styleCommand({ font: { name: value, scheme: 'none' } })) : undefined),
    tools.select(['字号', 'Font size'], stringValue(style.fontSize), fontSizes, styleCommand({}) ? value => dispatch(styleCommand({ font: { size: Number(value) } })) : undefined),
    tools.command(['加粗', 'Bold'], 'bold', styleCommand({ font: { bold: !(style.bold || numeric(style.fontWeight) >= 600) } }), { pressed: Boolean(style.bold || numeric(style.fontWeight) >= 600), compact: true }),
    tools.command(['斜体', 'Italic'], 'italic', styleCommand({ font: { italic: style.fontStyle !== 'italic' } }), { pressed: style.fontStyle === 'italic', compact: true }),
    tools.command(['下划线', 'Underline'], 'underline', styleCommand({ font: { underline: stringValue(style.textDecoration).includes('underline') ? 'none' : 'single' } }), { pressed: stringValue(style.textDecoration).includes('underline'), compact: true }),
    tools.command(['边框', 'Borders'], 'grid-2x2', styleCommand({ border: Object.fromEntries(['left', 'right', 'top', 'bottom'].map(side => [side, { style: 'thin', color: sheetFontColor('#778496') }])) }), { compact: true }),
    tools.color(['填充颜色', 'Fill color'], solidColor(style.backgroundColor), styleCommand({}) ? value => dispatch(styleCommand({ fill: { pattern: 'solid', foreground: sheetFontColor(value) } })) : undefined),
    tools.color(['字体颜色', 'Font color'], solidColor(style.color), styleCommand({}) ? value => dispatch(styleCommand({ font: { color: sheetFontColor(value) } })) : undefined, 'type'),
  ] as const;
}

const pasteModes: readonly [SheetPasteMode, Caption, string][] = [
  ['all', ['全部', 'All'], 'clipboard-paste'],
  ['values', ['仅数值', 'Values only'], 'hash'],
  ['formulas', ['仅公式', 'Formulas only'], 'function-square'],
  ['formats', ['仅格式', 'Formats only'], 'paintbrush'],
  ['validation', ['仅数据验证', 'Validation only'], 'list-checks'],
  ['column-widths', ['仅列宽', 'Column widths only'], 'columns-2'],
  ['transpose', ['转置', 'Transpose'], 'arrow-down-up'],
];
export function sheetPasteItems(tools: OfficeTools, clipboard: Clipboard): MenuAction[] {
  return pasteModes.map(([mode, caption, icon]) => ({
    label: tools.label(caption), icon, run: () => tools.app.act(() => clipboard.paste(mode)),
  }));
}

export function sheetSelectionStyle(selection: SheetSelection | undefined, protection: Fields, changes: Fields | null): Fields | undefined {
  if (!selection || protection.sheet === true && (protection.formatCells !== false || changes?.protection)) return;
  const commands = (selection.ranges ?? [selection.range]).map(range => ({
    kind: 'sheet.setRangeStyle', sheetId: selection.sheet, range, style: changes,
  }));
  return commands.length > 1 ? { kind: 'document.batch', commands } : commands[0];
}

export function clearSheetSelection(tools: OfficeTools, selection: SheetSelection): Promise<void> {
  let total = 0;
  const commands = (selection.ranges ?? [selection.range]).map(reference => {
    const range = sheetRange(reference)!;
    const rows = range.end.row - range.start.row + 1;
    const columns = range.end.column - range.start.column + 1;
    total += rows * columns;
    if (total > 20_000) throw new Error(tools.label(['请缩小清除范围', 'Select a smaller range to clear']));
    return { kind: 'sheet.setRange', sheet: selection.sheet, startCell: sheetColumn(range.start.column) + range.start.row,
      values: Array.from({ length: rows }, () => Array<null>(columns).fill(null)) };
  });
  return tools.dispatch(commands.length === 1 ? commands[0]! : { kind: 'document.batch', commands });
}

export function sheetQuickFormat(tools: OfficeTools, selection: SheetSelection, protection: Fields): HTMLElement | undefined {
  const styleCommand = (style: Fields | null) => sheetSelectionStyle(selection, protection, style);
  if (!styleCommand({})) return;
  const panel = element('div', 'worksheet-quick-format');
  panel.setAttribute('role', 'toolbar');
  panel.setAttribute('aria-label', tools.label(['单元格快捷格式', 'Quick cell formatting']));
  const [family, size, ...formatting] = sheetFontControls(tools, selection.style ?? {}, styleCommand);
  family.classList.add('office-font-family');
  size.classList.add('office-font-size');
  panel.append(family, size, ...formatting);
  return panel;
}

export function sheetCellMenu(tools: OfficeTools, anchor: Anchor, selection: SheetSelection, protection: Fields,
  clipboard: Clipboard, format: () => void, reference?: MenuAction): void {
  const single = (selection.ranges?.length ?? 1) === 1;
  const structure = single && protection.sheet !== true;
  const {start, end} = sheetRange(selection.range)!;
  const command = (kind: string, properties: Fields) => structure ? { kind: 'sheet.' + kind, sheetId: selection.sheet, ...properties } : undefined;
  const cells = (kind: string, direction: string) => command(kind, { range: selection.range, direction });
  const label = (zh: string, en: string) => tools.label([zh, en]);
  tools.app.popups.menu(anchor, [
    { label: label('剪切', 'Cut'), icon: 'scissors', disabled: !single, run: () => tools.app.act(clipboard.cut) },
    { label: label('复制', 'Copy'), icon: 'copy', disabled: !single, run: () => tools.app.act(clipboard.copy) },
    { label: label('粘贴', 'Paste'), icon: 'clipboard-paste', disabled: !single, run: () => tools.app.act(() => clipboard.paste('all')) },
    { label: label('选择性粘贴', 'Paste special'), icon: 'clipboard-list', disabled: !single,
      children: sheetPasteItems(tools,clipboard), run: () => {} },
    { label: label('插入', 'Insert'), icon: 'plus', disabled: !structure, separated: true, run: () => {}, children: [
      tools.item(['插入行', 'Insert rows'], command('insertRows', { beforeRow:start.row,count:end.row-start.row+1 })),
      tools.item(['插入列', 'Insert columns'], command('insertColumns', { beforeColumn:start.column,count:end.column-start.column+1 })),
      tools.item(['插入单元格，右移','Insert cells, shift right'], cells('insertCells','right')),
      tools.item(['插入单元格，下移','Insert cells, shift down'], cells('insertCells','down')),
    ] },
    { label: label('删除', 'Delete'), icon: 'trash-2', disabled: !structure, run: () => {}, children: [
      tools.item(['删除行', 'Delete rows'], command('deleteRows', { startRow:start.row,count:end.row-start.row+1 })),
      tools.item(['删除列', 'Delete columns'], command('deleteColumns', { startColumn:start.column,count:end.column-start.column+1 })),
      tools.item(['删除单元格，左移','Delete cells, shift left'], cells('deleteCells','left')),
      tools.item(['删除单元格，上移','Delete cells, shift up'], cells('deleteCells','up')),
    ] },
    { label: label('清除内容', 'Clear contents'), icon: 'eraser', run: () => tools.app.act(() => clearSheetSelection(tools,selection)) },
    tools.item(['清除格式', 'Clear formatting'], sheetSelectionStyle(selection,protection,null)),
    { label: label('设置单元格格式', 'Format cells'), icon: 'sliders-horizontal', separated: true,
      disabled: !sheetSelectionStyle(selection,protection,{}), run:format },
    ...(reference ? [{ ...reference, separated:true }] : []),
  ], { toolbar: sheetQuickFormat(tools,selection,protection) });
}
