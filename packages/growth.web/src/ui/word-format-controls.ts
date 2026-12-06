import { element } from './dom.js';
import { object, records, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeOption, OfficeTools } from './office-ribbon.js';
import { fontSizes, typefaces } from './office-workbench.js';

export const isWordTextEditable = (runs: Fields[]) => runs.every(run => !run.resourceId && !run.image && !run.field && !run.revision && !run.contentControl
  && !run.reviewMarkers && !run.href && !run.lastRenderedPageBreak && (!run.break || object(run.break).kind === 'line') && !run.ruby && !run.noteReference && !run.drawing && !run.dynamicBlock && !run.math);

const underlineOptions: OfficeOption[] = [
  ['none', ['无下划线', 'None']], ['single', ['单线', 'Single']], ['double', ['双线', 'Double']],
  ['dotted', ['点线', 'Dotted']], ['dash', ['虚线', 'Dashed']], ['wave', ['波浪线', 'Wavy']],
];
const highlightOptions: OfficeOption[] = [
  ['none', ['无高亮', 'None']], ['yellow', ['黄色', 'Yellow']], ['green', ['绿色', 'Green']],
  ['cyan', ['青色', 'Cyan']], ['magenta', ['品红', 'Magenta']], ['blue', ['蓝色', 'Blue']], ['red', ['红色', 'Red']],
  ['darkYellow', ['深黄', 'Dark yellow']], ['darkGreen', ['深绿', 'Dark green']], ['darkCyan', ['深青', 'Dark cyan']],
  ['darkMagenta', ['深品红', 'Dark magenta']], ['darkBlue', ['深蓝', 'Dark blue']], ['darkRed', ['深红', 'Dark red']],
  ['black', ['黑色', 'Black']], ['white', ['白色', 'White']], ['darkGray', ['深灰', 'Dark gray']], ['lightGray', ['浅灰', 'Light gray']],
];
const emphasis = [
  ['bold', ['加粗', 'Bold'], 'bold'], ['italic', ['斜体', 'Italic'], 'italic'],
  ['strike', ['删除线', 'Strikethrough'], 'strikethrough'],
] as const;

export type WordFormatRange = { paragraph?: Fields; start: number; end: number };
const batch = (commands: Fields[]): Fields | undefined => commands.length > 1 ? { kind: 'document.batch', commands } : commands[0];

export function wordParagraphStyles(word: Fields): OfficeOption[] {
  return [['', ['默认段落样式', 'Default paragraph style']], ...records(word.styles)
    .filter(style => style.type === 'paragraph' && typeof style.id === 'string')
    .map(style => [stringValue(style.id), [stringValue(style.name ?? style.id), stringValue(style.name ?? style.id)]] as const)];
}

export function wordRunFormatting(ranges: WordFormatRange[]) {
  const selections = ranges.map(({ paragraph, start, end }) => ({ paragraphId: stringValue(paragraph?.id), start, end, runs: records(paragraph?.runs) }));
  const formats = selections.flatMap(({ runs, start, end }) => {
    let offset = 0;
    const selected = runs.filter(run => {
      const from = offset;
      offset += stringValue(run.text).length;
      return from < end && start < offset;
    });
    return (selected.length ? selected : runs.slice(0, 1)).map(run => ({ ...run, ...object(run.style) }));
  });
  const format = formats[0] ?? {};
  const canFormat = selections.length > 0 && selections.every(({ paragraphId, start, end, runs }) =>
    paragraphId && start < end && isWordTextEditable(runs.map(({ href: _, ...run }) => run)));
  const patch = (changes: Fields) => canFormat ? batch(selections.map(({ paragraphId, start, end }) =>
    ({ kind: 'word.setRunFormat', paragraphId, startOffset: start, endOffset: end, format: changes }))) : undefined;
  const uniform = (key: string) => formats.every(item => item[key] === format[key]);
  const pressed = (key: string) => formats.length > 0 && formats.every(item => item[key] === true);
  const toggle = (key: string) => patch({ [key]: !pressed(key) });
  return { canFormat, format, formats, patch, pressed, toggle, uniform };
}

export function wordFontControls(tools: OfficeTools, formatting: ReturnType<typeof wordRunFormatting>, floating = false) {
  const { canFormat, format, formats, patch, pressed, toggle, uniform } = formatting;
  const valueFor = (key: string) => uniform(key) ? stringValue(format[key]) : tools.label(['混合', 'Mixed']);
  const anchor = floating ? 'position' : 'element';
  const selection = (label: Caption, icon: string, key: string, options: readonly OfficeOption[], update: (value: string) => Fields) =>
    floating ? tools.menu(label, icon, options.map(([value, caption]) => ({
      ...tools.item(caption, patch(update(value))), checked: uniform(key) && valueFor(key) === value,
    })), true, anchor) : tools.select(label, valueFor(key), options, canFormat ? value => {
      if (options.some(([option]) => option === value)) tools.app.act(() => tools.dispatch(patch(update(value))!));
    } : undefined);
  const family = selection(['字体', 'Font family'], 'type', 'fontFamily', typefaces, value => ({ fontFamily: value }));
  const size = selection(['字号', 'Font size'], 'a-large-small', 'fontSize', fontSizes, value => ({ fontSize: Number(value) }));
  const switches = emphasis.map(([key, caption, glyph]) => {
    const control = tools.command(caption, glyph, toggle(key), { pressed: pressed(key), compact: true });
    if (!uniform(key) && formats.some(item => item[key] === true)) control.setAttribute('aria-pressed', 'mixed');
    return control;
  });
  const underline = tools.menu(['下划线样式', 'Underline style'], 'underline', canFormat
    ? underlineOptions.map(([value, label]) => tools.item(label, patch({ underlineStyle: value }))) : [], true, anchor);
  const highlight = tools.menu(['文字高亮', 'Highlight color'], 'highlighter', canFormat
    ? highlightOptions.map(([value, label]) => tools.item(label, patch({ highlightName: value }))) : [], true, anchor);
  const color = floating
    ? tools.form(['字体颜色', 'Font color'], 'palette', [{ id: 'color', label: ['颜色', 'Color'],
      value: solidColor(format.color) || '#222222', type: 'color' }], canFormat ? ({ color }) => patch({ color })! : undefined, anchor)
    : tools.color(['字体颜色', 'Font color'], solidColor(format.color),
      canFormat ? color => tools.app.act(() => tools.dispatch(patch({ color })!)) : undefined, 'type');
  if (floating) {
    color.classList.add('office-compact');
    color.querySelector('.office-action-label')?.remove();
  } else if (!uniform('color')) {
    color.dataset.wordMixedColor = '';
    color.querySelector('input')?.setAttribute('aria-description', tools.label(['混合', 'Mixed']));
  }
  return { family, size, switches, underline, highlight, color };
}

export function wordSelectionFormatBar(tools: OfficeTools, ranges: WordFormatRange[], word: Fields): HTMLElement | undefined {
  const formatting = wordRunFormatting(ranges);
  if (!formatting.canFormat) return;
  const { family, size, switches, underline, highlight, color } = wordFontControls(tools, formatting, true);
  const styles = tools.menu(['段落样式', 'Paragraph style'], 'heading', wordParagraphStyles(word).map(([styleId, caption]) =>
    tools.item(caption, batch(ranges.map(({ paragraph }) => ({
      kind: 'word.setParagraphFormat', paragraphId: paragraph?.id, paragraphFormat: { styleId: styleId || null },
    }))))), true, 'position');
  const toolbar = element('div', 'word-selection-toolbar');
  toolbar.setAttribute('role', 'toolbar');
  toolbar.setAttribute('aria-label', tools.label(['选区格式栏', 'Selection formatting']));
  toolbar.append(family, size, ...switches, underline, highlight, color, styles);
  for (const control of toolbar.querySelectorAll<HTMLButtonElement>('button')) control.title = control.getAttribute('aria-label') ?? '';
  toolbar.addEventListener('mousedown', event => event.preventDefault());
  return toolbar;
}

export function wordTextFormatMenu(tools: OfficeTools, ranges: WordFormatRange[]) {
  const formatting = wordRunFormatting(ranges);
  return formatting.canFormat ? [
    ...emphasis.map(([key, caption, glyph]) => ({
      ...tools.item(caption, formatting.toggle(key), glyph), checked: formatting.pressed(key),
    })),
    tools.item(['清除文字格式', 'Clear text formatting'], formatting.patch({ clear: true }), 'eraser'),
  ] : [];
}
