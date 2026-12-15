import { button, element, input } from './dom.js';
import { object, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeOption, OfficeTools } from './office-ribbon.js';
import { fontSizes, typefaces } from './office-workbench.js';
import { wordColorPicker } from './word-color-picker.js';
import type { WordTypography } from './word-typography.js';
import { decorateWordRun, quickUnderlines } from './word-run-decoration.js';
import { wordFontCombo } from './word-font-combo.js';

export const isWordTextEditable = (runs: Fields[]) => runs.every(run => !run.resourceId && !run.image && !run.field && !run.revision && !run.contentControl
  && !run.reviewMarkers && !run.href && !run.lastRenderedPageBreak && (!run.break || object(run.break).kind === 'line') && !run.ruby && !run.noteReference && !run.drawing && !run.dynamicBlock && !run.math);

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

// Keep disjoint ranges separate so applying a format cannot touch an intervening run.
export function wordSimilarText(source:Fields, from:number, to:number, paragraphs:Fields[]) {
  const sample=wordRunFormatting([{paragraph:source,start:from,end:to}]).formats[0];
  if (!sample) return [];
  const signature=(run:Fields)=>JSON.stringify([
    run.fontFamily,run.eastAsiaFont,run.asciiFont,run.fontSize,!!run.bold,!!run.italic,!!run.strike,!!run.doubleStrike,
    run.underlineStyle??'none',stringValue(run.color).replace(/^#/u,'').toUpperCase(),
    run.highlightName??'none',run.verticalAlign??'baseline',run.characterSpacing??0,run.scaling??100,
  ]);
  const expected=signature(sample);
  const matched:{id:string;start:number;end:number}[]=[];
  for (const paragraph of paragraphs) {
    const id=stringValue(paragraph.id);
    let offset=0;
    for (const run of records(paragraph.runs)) {
      const start=offset;
      offset+=stringValue(run.text).length;
      if (!id || offset===start || !isWordTextEditable([run]) || signature({...run,...object(run.style)})!==expected) continue;
      const previous=matched.at(-1);
      if (previous && previous.id===id && previous.end===start) previous.end=offset;
      else matched.push({id,start,end:offset});
    }
  }
  return matched;
}

export function wordParagraphStyles(word: Fields): OfficeOption[] {
  return [['', ['默认段落样式', 'Default paragraph style']], ...records(word.styles)
    .filter(style => style.type === 'paragraph' && typeof style.id === 'string')
    .map(style => [stringValue(style.id), [stringValue(style.name ?? style.id), stringValue(style.name ?? style.id)]] as const)];
}

export function wordParagraphStyleGallery(tools: OfficeTools, word: Fields, current: string | 'mixed',
  apply?: (style: string) => void, holdTarget?: () => (() => void) | undefined,
  previewFont?: (format?: Fields, paragraph?: boolean) => void): HTMLElement {
  const caption: Caption = ['样式图库', 'Style gallery'];
  const action = tools.action(caption, 'layout-grid', anchor => {
    if (!apply) return;
    const release = holdTarget?.();
    const sheet = records(object(word.styleSheet).styles);
    const styles = wordParagraphStyles(word).map(([id, name]) => ({
      id, name, style: sheet.find(style => style.id === id),
    })).filter(item => item.style?.hidden !== true && item.style?.locked !== true);
    const panel = element('div', 'menu word-style-gallery');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', tools.label(caption));
    if (current === 'mixed') panel.append(element('p', 'word-style-gallery-mixed', tools.label(['混合段落样式', 'Mixed paragraph styles'])));
    const searchLabel = tools.label(['筛选段落样式', 'Filter paragraph styles']);
    const search = input(searchLabel, '', 'search');
    search.placeholder = searchLabel;
    search.spellcheck = false;
    const filter=element('select','office-select');
    filter.setAttribute('aria-label',tools.label(['段落样式分类','Paragraph style category']));
    for (const [key,label] of [
      ['all',['全部样式','All styles']],['headings',['标题','Headings']],
      ['body',['正文样式','Body styles']],['custom',['自定义样式','Custom styles']],
    ] as const) filter.append(new Option(tools.label(label),key));
    panel.append(search,filter);
    const list = element('div', 'word-style-gallery-tiles');
    list.setAttribute('role', 'radiogroup');
    list.setAttribute('aria-label', tools.label(['段落样式', 'Paragraph style']));
    const tiles = styles.map(({ id, name, style }) => {
      const title = tools.label(name);
      const tile = button(title, () => { tools.app.popups.close(); apply(id) });
      tile.setAttribute('role', 'radio');
      tile.setAttribute('aria-checked', String(current === id));
      tile.dataset.wordParagraphStyle = id;
      const sample = element('span', 'word-style-gallery-sample', title);
      const format = object(style?.runFormat);
      const heading=/^(?:heading|标题)\s*[1-9]$/iu.test(id) || /^(?:heading|标题)\s*[1-9]$/iu.test(title)
        || Number(object(style?.paragraphFormat).outlineLevel)<9;
      tile.dataset.styleGroup=heading?'headings':'body';
      if (style?.customStyle) tile.dataset.customStyle='';
      for(const event of ['pointerenter','focus'])tile.addEventListener(event, () => previewFont?.(format,true));
      for(const event of ['pointerleave','blur'])tile.addEventListener(event, () => previewFont?.());
      if (format.bold === true) sample.style.fontWeight = '700';
      if (format.italic === true) sample.style.fontStyle = 'italic';
      if (typeof format.fontFamily === 'string') sample.style.fontFamily = format.fontFamily;
      if (typeof format.color === 'string' && /^#?[0-9a-f]{6}$/iu.test(format.color)) {
        sample.style.color = '#' + format.color.replace(/^#/u, '');
      }
      if (typeof format.fontSize === 'number') sample.style.fontSize = Math.max(10, Math.min(19, format.fontSize)) + 'pt';
      tile.append(sample);
      return tile;
    });
    const initial = 9;
    const selected = tiles.find(tile => tile.getAttribute('aria-checked') === 'true');
    if (selected && tiles.indexOf(selected) >= initial) tiles.splice(1, 0, ...tiles.splice(tiles.indexOf(selected), 1));
    let expanded = false;
    const more = button(tools.label(['更多样式', 'More styles']), () => {
      expanded = true;
      showMatches();
      list.querySelectorAll('button')[initial]?.focus();
    }, undefined, 'word-style-gallery-more');
    const empty = element('div', 'muted', tools.label(['没有匹配样式', 'No matching styles']));
    empty.setAttribute('role', 'status');
    panel.append(list, empty, more);
    function showMatches() {
      const query = search.value.trim().toLocaleLowerCase();
      previewFont?.();
      const matches=tiles.filter(tile=>(filter.value==='all' || filter.value===tile.dataset.styleGroup ||
        filter.value==='custom' && tile.dataset.customStyle!==undefined) &&
        (!query || (tile.textContent+' '+tile.dataset.wordParagraphStyle).toLocaleLowerCase().includes(query)));
      list.replaceChildren(...(expanded || query ? matches : matches.slice(0,initial)));
      empty.hidden = matches.length !== 0;
      more.hidden = Boolean(query) || expanded || matches.length <= initial;
    }
    showMatches();
    search.addEventListener('input', showMatches);
    filter.addEventListener('change',showMatches);
    search.addEventListener('keydown', event => {
      if (event.isComposing) return;
      const shown = [...list.querySelectorAll<HTMLButtonElement>('button')];
      if (!shown.length) return;
      if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
        event.preventDefault();
        (event.key === 'ArrowDown' ? shown[0] : shown.at(-1))?.focus();
      } else if (event.key === 'Enter' && shown.length === 1) {
        event.preventDefault();
        shown[0]?.click();
      }
    });
    list.addEventListener('keydown', event => {
      if (event.isComposing || !(event.target instanceof HTMLButtonElement)) return;
      if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        event.stopPropagation();
        event.target.click();
        return;
      }
      const columns=getComputedStyle(list).gridTemplateColumns.split(' ').length;
      const directions: Record<string, number> = { ArrowDown: columns, ArrowUp: -columns, ArrowLeft: -1, ArrowRight: 1,
        Home:-tiles.length,End:tiles.length };
      const delta = directions[event.key];
      if (!delta) return;
      event.preventDefault();
      const shown = [...list.querySelectorAll<HTMLButtonElement>('button')];
      shown[Math.max(0, Math.min(shown.length - 1, shown.indexOf(event.target) + delta))]?.focus();
    });
    anchor.setAttribute('aria-expanded', 'true');
    tools.app.popups.toolbar(() => anchor.isConnected ? anchor.getBoundingClientRect() : undefined, panel, () => {
      anchor.setAttribute('aria-expanded', 'false');
      previewFont?.();
      release?.();
    }, anchor);
    search.focus({ preventScroll: true });
  }, { disabled: !apply, compact: true });
  action.setAttribute('aria-haspopup', 'dialog');
  action.setAttribute('aria-expanded', 'false');
  return action;
}

// Mirrors the native permission check for tool availability. The session validates
// the range again for every command, including each member of a batch.
export function wordRangePermission(word:Fields) {
  const protection=object(object(word.settings).documentProtection);
  if (protection.enforcement && protection.edit==='comments') return () => false;
  if (!protection.enforcement || protection.edit!=='readOnly') return undefined;
  const order=new Map<string,number>();
  const visit=(blocks:Fields[])=>{
    for(const block of blocks){
      if(block.type==='paragraph') order.set(stringValue(block.id),order.size);
      if(block.type==='table') for(const row of records(block.rows)) for(const cell of records(row.cells)) visit(records(cell.blocks));
    }
  };
  visit(records(word.blocks));
  const allowed=records(word.editableRanges).filter(r=>r.group==='everyone' && !r.editor && r.colFirst===undefined && r.colLast===undefined);
  return (paragraphId:string,from:number,to:number)=>{
    const index=order.get(paragraphId);
    if(index===undefined) return false;
    return allowed.some(range=>{
      const first=object(range.start),last=object(range.end);
      const a=order.get(stringValue(first.paragraphId)),b=order.get(stringValue(last.paragraphId));
      return a!==undefined && b!==undefined && (a<index || a===index && Number(first.offset)<=from)
        && (b>index || b===index && to<=Number(last.offset));
    });
  };
}
export function wordRangeAllowed(word:Fields, ranges:WordFormatRange[]) {
  const permits=wordRangePermission(word);
  return !permits || ranges.length>0 && ranges.every(({paragraph,start,end})=>permits(stringValue(paragraph?.id),start,end));
}
// WPS has named menu sizes (e.g. 小三 = 15) that aren't increments.
const wordSizeSteps = [1,2,3,4,5,5.5,6.5,7.5,8,9,10,10.5,11,12,14,16,18,20,22,24,26,28,30,36,48,56,72,96,100];
function nextSize(value: unknown, step: 1 | -1): number {
  const size = Number(value) || 11;
  if (step > 0) return wordSizeSteps.find(pt => pt > size) ?? Math.min(1638, (Math.floor(size / 10) + 1) * 10);
  if (size > 100) return (Math.ceil(size / 10) - 1) * 10;
  return wordSizeSteps.findLast(pt => pt < size) ?? 1;
}

export function wordRunFormatting(ranges: WordFormatRange[], typingFormat?: Fields, permitted=true) {
  const selections = ranges.map(({ paragraph, start, end }) => ({ paragraphId: stringValue(paragraph?.id), start, end,
    plainControl: paragraph?.wordPlainTextControl === true, runs: records(paragraph?.runs) }));
  const formats = selections.flatMap(({ runs, start, end }) => {
    let offset = 0;
    const selected = runs.filter(run => {
      const from = offset;
      offset += stringValue(run.text).length;
      return start === end ? from < start && start <= offset : from < end && start < offset;
    });
    return (selected.length ? selected : runs.slice(0, 1)).map(run => ({ ...run, ...object(run.style) }));
  });
  const [first] = selections;
  const insertionMode = permitted && typingFormat !== undefined && selections.length === 1 && first?.paragraphId && !first.plainControl && first.start === first.end;
  if (insertionMode) {
    const inherited = { ...formats[0] };
    if (typingFormat?.clear) for (const name of Object.keys(object(inherited.directFormat))) delete inherited[name];
    formats.splice(0, formats.length, { ...inherited, ...typingFormat });
  }
  const format = formats[0] ?? {};
  const canFormat = Boolean(insertionMode) || permitted && selections.length > 0 && selections.every(({ paragraphId, start, end, plainControl, runs }) =>
    paragraphId && !plainControl && start < end && isWordTextEditable(runs.map(({ href: _, ...run }) => run)));
  const patch = (changes: Fields): Fields | undefined => insertionMode
    ? { kind: 'word.setTypingFormat', paragraphId: first.paragraphId, offset: first.start, format: changes }
    : canFormat ? batch(selections.map(({ paragraphId, start, end }) =>
      ({ kind: 'word.setRunFormat', paragraphId, startOffset: start, endOffset: end, format: changes }))) : undefined;
  const uniform = (key: string) => formats.every(item => item[key] === format[key]);
  const pressed = (key: string) => formats.length > 0 && formats.every(item => item[key] === true);
  // WPS switches a mixed bold selection using the first selected character
  // in document order. Keep the toolbar's mixed indicator independent of it.
  const toggle = (key: string) => patch({ [key]: key === 'bold' ? format.bold !== true : !pressed(key) });
  // Apply a relative step to each intersecting run, including partial first and last runs.
  function stepSize(step: 1 | -1) {
    if (!canFormat) return;
    if (insertionMode || uniform('fontSize')) {
      const size = nextSize(format.fontSize, step);
      return size === format.fontSize ? undefined : patch({fontSize: size});
    }
    return batch(selections.flatMap(({ paragraphId, start, end, runs }) => {
      let pos = 0;
      return runs.flatMap(run => {
        const startOffset = Math.max(start, pos);
        pos += stringValue(run.text).length;
        const endOffset = Math.min(end, pos);
        if (startOffset >= endOffset) return [];
        const old = object(run.style).fontSize ?? run.fontSize;
        const fontSize = nextSize(old, step);
        return old === fontSize ? [] : [{kind: 'word.setRunFormat', paragraphId, startOffset, endOffset, format: { fontSize }}];
      });
    }));
  }
  const underlineStates = formats.map(style=>Boolean(style.underlineStyle && style.underlineStyle !== 'none'));
  const underlined = underlineStates.length > 0 && underlineStates.every(Boolean);
  const mixedUnderline = !underlined && underlineStates.some(Boolean);
  const toggleUnderline = () => patch({underlineStyle:underlined ? 'none' : 'single'});
  return { canFormat, format, formats, patch, pressed, toggle, uniform, stepSize, underlined, mixedUnderline, toggleUnderline };
}

type LastFormat = { strike:'single'|'double'; script:'superscript'|'subscript'; underlineStyle:string; underlineColor?:string; color:Fields; highlightName:string };
const lastFormats=new WeakMap<OfficeTools,LastFormat>();
export function lastWordFormat(tools:OfficeTools):LastFormat {
  let last=lastFormats.get(tools);
  if(!last) {
    last={strike:'single',script:'superscript',underlineStyle:'single',color:{color:'#FF0000',themeColor:null},highlightName:'yellow'};
    lastFormats.set(tools,last);
  }
  return last;
}

export function wordFontControls(tools: OfficeTools, formatting: ReturnType<typeof wordRunFormatting>, floating = false,
  word: Fields = {}, previewColor?: (color?: string) => void, holdColorTarget?: () => (() => void) | undefined,
  previewFont?: (format?: Fields) => void, typography?: WordTypography, split=false) {
  const { canFormat, format, formats, patch, pressed, toggle, uniform } = formatting;
  const valueFor = (key: string) => uniform(key) ? stringValue(format[key]) : tools.label(['混合', 'Mixed']);
  const anchor = floating ? 'position' : 'element';
  const selection = (label: Caption, icon: string, key: string, options: readonly OfficeOption[], update: (value: string) => Fields) =>
    floating ? tools.menu(label, icon, options.map(([value, caption]) => ({
      ...tools.item(caption, patch(update(value))), checked: uniform(key) && valueFor(key) === value,
    })), true, anchor) : wordFontCombo(tools, label, key === 'fontSize' ? 'size' : 'family', valueFor(key), options,
      canFormat ? value => tools.app.act(() => tools.dispatch(patch(update(value))!)) : undefined, holdColorTarget,
      value => previewFont?.(value ? update(value) : undefined), typography);
  const family = selection(['字体', 'Font family'], 'type', 'fontFamily',
    floating ? typefaces : [...typefaces, ...records(word.fonts).flatMap(font => {
      const name = stringValue(font.name);
      return name && !typefaces.some(([family]) => family === name) ? [[name, [name, name]] as const] : [];
    })], value => ({ fontFamily: value }));
  const size = selection(['字号', 'Font size'], 'a-large-small', 'fontSize', fontSizes, value => ({ fontSize: Number(value) }));
  const switches = emphasis.map(([key, caption, glyph]) => {
    const control = tools.command(caption, glyph, toggle(key), { pressed: pressed(key), compact: true });
    if (!uniform(key) && formats.some(item => item[key] === true)) control.setAttribute('aria-pressed', 'mixed');
    return control;
  });
  const last=lastWordFormat(tools);
  function pick(option:OfficeOption, key:'underlineStyle'|'highlightName') {
    const [value,label]=option;
    const action=tools.item(label,patch({[key]:value}));
    return {...action,run:()=>{
      if(key==='highlightName'||value!=='none')last[key]=value;
      if(key==='underlineStyle')last.underlineColor=uniform('underlineColor') && typeof format.underlineColor==='string' ? format.underlineColor : undefined;
      action.run?.();
    }};
  }
  const underline = tools.menu(['下划线样式', 'Underline style'], 'underline', canFormat
    ? quickUnderlines.map(option=>{
      const [style]=option;
      const checked=uniform('underlineStyle') && format.underlineStyle===style;
      return {
        ...pick(option,'underlineStyle'),checked,icon:checked?'check':undefined,
        sample:()=>{
          const swatch=element('span','word-underline-sample','\u00a0'.repeat(18));
          swatch.setAttribute('aria-hidden','true');
          swatch.dataset.underline=style;
          decorateWordRun(swatch,{style,color:''},false,false);
          return swatch;
        },
      };
    }) : [], true, anchor);
  const highlight = tools.menu(split?['文字高亮选项','Highlight options']:['文字高亮', 'Highlight color'], 'highlighter', canFormat
    ? highlightOptions.map(option=>pick(option,'highlightName')) : [], true, anchor);
  const color = wordColorPicker(tools, word, format.color,
    canFormat ? values => {
      last.color=values;
      tools.app.act(() => tools.dispatch(patch(values)!));
    } : undefined, previewColor, holdColorTarget,split);
  if (!uniform('color')) {
    color.dataset.wordMixedColor = '';
    color.setAttribute('aria-description', tools.label(['混合', 'Mixed']));
  }
  return { family, size, switches, underline, highlight, color };
}

export function wordSelectionFormatBar(tools: OfficeTools, ranges: WordFormatRange[], word: Fields, previewColor?: (color?: string) => void,
  holdColorTarget?: () => (() => void) | undefined): HTMLElement | undefined {
  const formatting = wordRunFormatting(ranges);
  if (!formatting.canFormat) return;
  const { family, size, switches, underline, highlight, color } = wordFontControls(tools, formatting, true, word, previewColor, holdColorTarget);
  const styles = tools.menu(['段落样式', 'Paragraph style'], 'heading', wordParagraphStyles(word).map(([styleId, caption]) =>
    tools.item(caption, batch(ranges.map(({ paragraph }) => ({
      kind: 'word.setParagraphFormat', paragraphId: paragraph?.id, paragraphFormat: { styleId: styleId || null },
    }))))), true, 'position');
  const toolbar = element('div', 'word-selection-toolbar');
  toolbar.setAttribute('role', 'toolbar');
  toolbar.setAttribute('aria-label', tools.label(['选区格式栏', 'Selection formatting']));
  toolbar.append(family, size, ...switches, underline, highlight, color);
  if (!object(object(word.settings).documentProtection).enforcement) toolbar.append(styles);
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
