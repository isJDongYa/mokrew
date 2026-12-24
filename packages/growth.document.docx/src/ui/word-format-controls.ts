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
import type { WordRibbonCommand, WordTools } from './word-tools.js';
import type { WordRunPatch } from '../engine/docxRuntime/wordCommandInputs.js';
import type { WordDocumentEditCommand, WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { wordPermissionOrder, wordPublicRanges, wordReadOnlyPermission } from '@mokrew/docx-shared/permissions';
import type { WordRevisionRange } from '@mokrew/docx-shared/revision-selection';
import { paragraphStyleCreator, wordStyleSetStorage, type WordStyleSource } from './word-style-controls.js';
import { wordStyleLabels, wordStylePreview, wordStyleShortcuts, wordStylePriorityOrder } from './word-paragraph-layout.js';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { omitUndefined, optionalField, itemAt, object, records, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { alignments, fontSizes, typefaces } from '@mokrew/document/ui/office-workbench';
import { wordColorPalette, wordColorPicker } from './word-color-picker.js';
import { wordRangeFamily } from './word-typography.js';
import { decorateWordRun, quickUnderlines } from './word-run-decoration.js';
import { wordFragmentStart, wordFragmentEnd, wordTextPoint } from './word/render/word-paragraph-flow.js';
import { wordFontCombo, type WordThemeFontChoice } from './word-font-combo.js';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';

export const isWordTextEditable = (runs: Fields[]) => runs.every(run => !run.resourceId && !run.image && !run.field && !run.revision && !run.contentControl
  && !run.reviewMarkers && !run.href && !run.lastRenderedPageBreak && (!run.break || object(run.break).kind === 'line') && !run.ruby && !run.noteReference && !run.drawing && !run.dynamicBlock && !run.math);

// Match Word's named highlights. CSS green and the CSS dark colours have
// different values from w:highlight, including the two grey swatches.
const highlightInks: Record<string, string> = {
  yellow:'#FFFF00', green:'#00FF00', cyan:'#00FFFF', magenta:'#FF00FF',
  blue:'#0000FF', red:'#FF0000', white:'#FFFFFF', darkBlue:'#000080',
  darkCyan:'#008080', darkGreen:'#008000', darkMagenta:'#800080', darkRed:'#800000',
  darkYellow:'#808000', darkGray:'#808080', lightGray:'#C0C0C0', black:'#000000',
};
export const wordHighlightInk = (key:string) => highlightInks[key] ?? 'transparent';

const highlightOptions: OfficeOption[] = [
  ['none', ['无高亮', 'None']], ['yellow', ['黄色', 'Yellow']], ['green', ['绿色', 'Green']],
  ['cyan', ['青色', 'Cyan']], ['magenta', ['品红', 'Magenta']], ['blue', ['蓝色', 'Blue']], ['red', ['红色', 'Red']],
  ['darkBlue', ['深蓝', 'Dark blue']], ['darkCyan', ['深青', 'Dark cyan']], ['darkGreen', ['深绿', 'Dark green']],
  ['darkMagenta', ['深品红', 'Dark magenta']], ['darkRed', ['深红', 'Dark red']], ['darkYellow', ['深黄', 'Dark yellow']],
  ['darkGray', ['深灰', 'Dark gray']], ['lightGray', ['浅灰', 'Light gray']], ['black', ['黑色', 'Black']],
  ['white', ['白色', 'White']],
];
const emphasis = [
  ['bold', ['加粗', 'Bold'], 'bold'], ['italic', ['斜体', 'Italic'], 'italic'],
  ['strike', ['删除线', 'Strikethrough'], 'strikethrough'],
] as const;

export type WordFormatRange = { paragraph?: Fields; start: number; end: number };

// Table cells are part of the body story. Enumerate their paragraphs once
// in logical order, regardless of how many page fragments show the header.
// Other stories keep their own address space and must not enter this range.
function bodyTextRange(blocks: Fields[], range: WordRevisionRange) {
  const paragraphs:Fields[]=[];
  let collecting=false, complete=false;
  function visit(items: Fields[]) {
    for (const block of items) {
      if (complete) return;
      if (block.type==='table') {
        for (const row of records(block.rows)) for (const cell of records(row.cells)) {
          if (complete) return;
          visit(records(cell.blocks));
        }
      } else if (block.type==='paragraph') {
        if (block.id===range.start.paragraphId) collecting=true;
        if (!collecting) continue;
        complete=block.id===range.end.paragraphId;
        if (!complete || range.end.offset>0) paragraphs.push(block);
      }
    }
  }
  visit(blocks);
  return complete ? paragraphs : [];
}

// Use the same logical text and paragraph boundaries in the ribbon and side panel.
// An end point at offset zero does not include the next paragraph.
export function wordFormattingTarget(bodyBlocks: Fields[], paragraph: Fields | undefined,
  range: WordRevisionRange | undefined, start: number, end: number) {
  const from = range && bodyBlocks.findIndex(block => block.id === range.start.paragraphId);
  const to = range && bodyBlocks.findIndex(block => block.id === range.end.paragraphId);
  const across = range && range.start.paragraphId !== range.end.paragraphId;
  // Preserve top-level indices for structural commands such as table conversion.
  const aligned = across ? bodyTextRange(bodyBlocks,range) : paragraph ? [paragraph] : [];
  const parts = across ? aligned.map(block => ({ paragraph: block,
    start: block.id === range.start.paragraphId ? range.start.offset : 0,
    end: block.id === range.end.paragraphId ? range.end.offset : stringValue(block.text).length,
  })).filter(item => item.start < item.end) : [{ ...optionalField('paragraph', paragraph), start, end }];
  const paragraphCommand = (changes: Fields) => {
    const commands = aligned.map(block => ({ kind: 'word.setParagraphFormat' as const, paragraphId: stringValue(block.id), paragraphFormat: changes }));
    return commands.length > 1 ? { kind: 'document.batch' as const, commands } : commands[0];
  };
  return { from, to, aligned, across, parts, paragraphCommand };
}

const batch = (commands: WordDocumentEditCommand[]): WordDocumentEditCommand | undefined => commands.length > 1 ? { kind: 'document.batch', commands } : commands[0];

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

export function wordParagraphStyleGallery(tools: WordTools, word: Fields, current: string | 'mixed',
  apply?: (style: string) => void, holdTarget?: () => ((() => void) & {isCurrent?:()=>boolean}) | undefined,
  previewFont?: (format?: Fields, paragraph?: boolean) => void, source?: WordStyleSource, clear?:WordRibbonCommand): HTMLElement {
  const caption: Caption = ['样式图库', 'Style gallery'];
  const action = tools.action(caption, 'layout-grid', anchor => {
    if (!apply) return;
    const release = holdTarget?.();
    const sheet = records(object(word.styleSheet).styles);
    const definitions = new Map(sheet.map(style=>[stringValue(style.id),style]));
    const {card}=wordStyleLabels(tools,definitions);
    const prioritized=wordStylePriorityOrder(word);
    const styles = wordStyleShortcuts(word).map(sample => {
      const style=definitions.get(sample.id);
      const {name,order}=card(sample);
      const {format,level}=wordStylePreview(sample,definitions);
      const priority=sample.id==='Caption' && !style?.customStyle ? 9.5 :
        order>4 && order<10 && style?.semiHidden ? 16 : order;
      return {id:sample.id, name, style, format, level, priority, original:sample.name};
    });
    if(!prioritized)styles.sort((a,b)=>a.priority-b.priority);
    const firstPage = 25;
    // Reserve the final slot for resetting explicit paragraph formatting.
    const active=styles.findIndex(item=>item.id===current);
    if(!prioritized && active>=firstPage-1)styles.splice(1,0,...styles.splice(active,1));
    const reset = tools.label(['默认段落样式','Default paragraph style']);
    styles.splice(firstPage-1,0,{id:'',name:reset,original:reset,style:undefined,format:{},level:undefined,priority:0});
    // Let the initial list scroll. More exposes semi-hidden headings as well.
    const initial=prioritized?styles.length:styles.filter(s=>s.priority!==16 || s.id===current).length;
    const panel = element('div', 'menu word-style-gallery word-paragraph-gallery');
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
    const header=element('div','word-style-gallery-header');
    header.append(element('strong','',tools.label(['预设样式','Preset styles'])),search,filter);
    panel.append(header);
    const list = element('div', 'word-style-gallery-tiles');
    list.setAttribute('role', 'radiogroup');
    list.setAttribute('aria-label', tools.label(['段落样式', 'Paragraph style']));
    const seen = new Set<string>();
    const tiles = styles.map(({ id, name, style, format, level, original }) => {
      const title = seen.has(name) ? name+' ('+id+')' : name;
      seen.add(name);
      const tile = button(title, () => {
        const valid = release?.isCurrent?.() ?? anchor.isConnected;
        tools.app.popups.close();
        if (valid) apply(id);
      });
      tile.setAttribute('role', 'radio');
      tile.setAttribute('aria-checked', String(current === id));
      tile.dataset.wordParagraphStyle = id;
      const sample = element('span', 'word-style-gallery-sample', title);
      const heading=/^(?:heading|标题)\s*[1-9]$/iu.test(id) || /^(?:heading|标题)\s*[1-9]$/iu.test(title)
        || Number(level??object(style?.paragraphFormat).outlineLevel)<9;
      tile.title=title;
      tile.dataset.styleName=original;
      tile.dataset.styleGroup=heading?'headings':'body';
      if (style?.customStyle) tile.dataset.customStyle='';
      for(const event of ['pointerenter','focus'])tile.addEventListener(event, () => previewFont?.(format,true));
      for(const event of ['pointerleave','blur'])tile.addEventListener(event, () => previewFont?.());
      if (format.bold === true) sample.style.fontWeight = '700';
      if (format.italic === true) sample.style.fontStyle = 'italic';
      const family=stringValue((/\p{Script=Han}/u.test(name) && format.eastAsiaFont) || format.fontFamily);
      if (family) sample.style.fontFamily = family;
      if (typeof format.color === 'string' && /^#?[0-9a-f]{6}$/iu.test(format.color)) {
        sample.style.color = '#' + format.color.replace(/^#/u, '');
      }
      if (typeof format.fontSize === 'number') sample.style.fontSize = Math.max(11, Math.min(21, format.fontSize)) + 'px';
      tile.replaceChildren(sample);
      return tile;
    });
    let expanded = false;
    const more = button(tools.label(['更多样式', 'More styles']), () => {
      expanded = true;
      showMatches();
      list.querySelectorAll('button')[initial]?.focus();
    }, undefined, 'word-style-gallery-more');
    const empty = element('div', 'muted', tools.label(['没有匹配样式', 'No matching styles']));
    empty.setAttribute('role', 'status');
    const actions=element('div','word-style-gallery-actions');
    const create=paragraphStyleCreator(tools,sheet,current,()=>source);
    create.querySelector('.office-action-label')?.append('…');
    more.textContent=tools.label(['显示更多样式','Show more styles']);
    const stored=wordStyleSetStorage(tools,word);
    const allowed=()=>release?.isCurrent?.() ?? trigger.isConnected;
    const clearButton=textButton(tools.label(['清除格式','Clear formatting']),()=>{
      const valid=allowed();
      tools.app.popups.close();
      if(valid && clear)tools.app.act(()=>tools.dispatch(clear));
    },'eraser');
    clearButton.disabled=!clear;
    const save=textButton(tools.label(['保存此文档为我的样式集','Save this document as my style set']),()=>{
      if(allowed())stored.save(save);
      else tools.app.popups.close();
    },'save');
    save.disabled=!stored.available;
    create.addEventListener('click',event=>{
      if(allowed())return;
      event.stopImmediatePropagation();
      tools.app.popups.close();
    },{capture:true});
    actions.append(create,clearButton,more,save);
    panel.append(list, empty, actions);
    function showMatches() {
      const query = search.value.trim().toLocaleLowerCase();
      previewFont?.();
      const matches=tiles.filter(tile=>(filter.value==='all' || filter.value===tile.dataset.styleGroup ||
        filter.value==='custom' && tile.dataset.customStyle!==undefined) &&
        (!query || [tile.textContent,tile.dataset.styleName,tile.dataset.wordParagraphStyle].join(' ').toLocaleLowerCase().includes(query)));
      const complete=expanded || !!query || filter.value!=='all';
      list.replaceChildren(...(complete ? matches : matches.slice(0,initial)));
      list.scrollTop=0;
      empty.hidden = matches.length !== 0;
      more.hidden = complete || matches.length <= initial;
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
      const layout=getComputedStyle(list);
      const columns=layout.gridTemplateColumns.split(' ').length;
      const stride=event.target.offsetHeight+(parseFloat(layout.rowGap)||0);
      const page=columns*Math.max(1,Math.round(list.clientHeight/(stride||1)));
      const directions: Record<string, number> = { ArrowDown: columns, ArrowUp: -columns, ArrowLeft: -1, ArrowRight: 1,
        PageUp:-page,PageDown:page,Home:-tiles.length,End:tiles.length };
      const delta = directions[event.key];
      if (!delta) return;
      event.preventDefault();
      const shown = [...list.querySelectorAll<HTMLButtonElement>('button')];
      shown[Math.max(0, Math.min(shown.length - 1, shown.indexOf(event.target) + delta))]?.focus();
    });
    const ribbon = anchor.closest('.document-ribbon');
    const command = anchor.dataset.officeCommandId;
    let trigger = anchor;
    trigger.setAttribute('aria-expanded', 'true');
    tools.app.popups.toolbar(() => {
      // Committing a candidate can repaint Home before the first scroll event.
      // Keep the open gallery only while its original edit target is still current.
      if (!trigger.isConnected) {
        if (!command || !ribbon?.isConnected || !release?.isCurrent?.()) return;
        const next = [...ribbon.querySelectorAll<HTMLButtonElement>('button[data-office-command-id]:enabled')]
          .find(node=>node.dataset.officeCommandId===command && node.getClientRects().length);
        if (!next) return;
        trigger.setAttribute('aria-expanded','false');
        trigger = next;
        trigger.setAttribute('aria-expanded','true');
      }
      const rect=trigger.getBoundingClientRect();
      if(!trigger.closest('.word-quick-styles'))return rect;
      // The expanded gallery ends at the strip's arrow, including after a resize.
      return new DOMRect(Math.max(6,rect.right-panel.offsetWidth),rect.y,panel.offsetWidth,rect.height);
    }, panel, () => {
      trigger.setAttribute('aria-expanded', 'false');
      previewFont?.();
      release?.();
    }, anchor);
    search.focus({ preventScroll: true });
  }, { disabled: !apply, compact: true });
  action.setAttribute('aria-haspopup', 'dialog');
  action.setAttribute('aria-expanded', 'false');
  return action;
}

// Paint only public exceptions recognized by the same range predicate as the ribbon.
// A highlight has no DOM text or hit area and never enters the document or print tree.
export function markWordEditableRanges(word: Fields, paragraphs: Map<string, HTMLElement[]>, signal: AbortSignal): void {
  const protection = object(object(word.settings).documentProtection);
  if (!CSS.highlights || !protection.enforcement || protection.edit !== 'readOnly') return;
  const allowed = wordPublicRanges(word);
  if (!allowed.length) return;
  const indices = wordPermissionOrder(word);
  const ids = [...indices.keys()];
  const marks: StaticRange[] = [];
  for (const range of allowed) {
    const start = object(range.start), end = object(range.end);
    const first = indices.get(stringValue(start.paragraphId)), last = indices.get(stringValue(end.paragraphId));
    if (first === undefined || last === undefined) continue;
    for (let i = first; i <= last; i++) {
      for (const fragment of paragraphs.get(itemAt(ids, i)) ?? []) {
        const from = Math.max(wordFragmentStart(fragment), i === first ? Number(start.offset) : 0);
        const to = Math.min(wordFragmentEnd(fragment), i === last ? Number(end.offset) : Infinity);
        if (!(from < to)) continue;
        const a = wordTextPoint(fragment, from), b = wordTextPoint(fragment, to);
        marks.push(new StaticRange({startContainer:a.node, startOffset:a.offset, endContainer:b.node, endOffset:b.offset}));
      }
    }
  }
  if (!marks.length) return;
  const name = 'word-editable-range';
  const highlight = CSS.highlights.get(name) ?? new Highlight();
  highlight.priority = -1;
  for (const mark of marks) highlight.add(mark);
  CSS.highlights.set(name, highlight);
  signal.addEventListener('abort', () => {
    for (const mark of marks) highlight.delete(mark);
    if (!highlight.size && CSS.highlights.get(name) === highlight) CSS.highlights.delete(name);
  }, { once: true });
}

// Mirrors the native permission check for tool availability. The session validates
// the range again for every command, including each member of a batch.
export function wordRangePermission(word:Fields) {
  const protection=object(object(word.settings).documentProtection);
  if (protection.enforcement && protection.edit==='comments') return () => false;
  return wordReadOnlyPermission(word)?.allows;
}
export function wordRangeAllowed(word:Fields, ranges:WordFormatRange[]) {
  const permits=wordRangePermission(word);
  return !permits || ranges.length>0 && ranges.every(({paragraph,start,end})=>permits(stringValue(paragraph?.id),start,end));
}
// The menu includes named sizes (e.g. 小三 = 15) that aren't increments.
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
  // The font box reflects the selected script. Keep presentation values
  // separate from the formatting objects shared by editing commands.
  const families: unknown[] = [];
  const formats = selections.flatMap(({ runs, start, end }) => {
    let offset = 0;
    const selected: Fields[] = [];
    for (const run of runs) {
      const text = stringValue(run.text);
      const from = offset;
      offset += text.length;
      const touches = start === end
        ? from < start && start <= offset || start === 0 && from === 0
        : from < end && start < offset;
      if (!touches) continue;
      const item = { ...run, ...object(run.style) };
      let sample: string;
      if (start === end) {
        const at = Math.max(0, start - from - 1);
        const first = at && /[\uDC00-\uDFFF]/u.test(text[at] ?? '') ? at - 1 : at;
        const point = text.codePointAt(first);
        sample = point === undefined ? '' : String.fromCodePoint(point);
      } else sample = text.slice(Math.max(0, start - from), end - from);
      selected.push(item);
      families.push(wordRangeFamily(item, sample));
      if (offset >= end) break;
    }
    return selected;
  });
  const [first] = selections;
  const insertionMode = permitted && typingFormat !== undefined && selections.length === 1 && first?.paragraphId && !first.plainControl && first.start === first.end;
  if (insertionMode) {
    const inherited = { ...formats[0] };
    if (typingFormat?.clear) for (const name of Object.keys(object(inherited.directFormat))) delete inherited[name];
    formats.splice(0, formats.length, { ...inherited, ...typingFormat });
    if (typingFormat?.fontFamily || typingFormat?.clear) families[0] = formats[0]?.fontFamily;
  }
  const format = formats[0] ?? {};
  const canFormat = Boolean(insertionMode) || permitted && selections.length > 0 && selections.every(({ paragraphId, start, end, plainControl, runs }) => {
    if (!paragraphId || plainControl || start >= end) return false;
    // A PAGE or NUMPAGES field elsewhere in the same header/footer does not
    // participate in the edit. Keep the protection on the field itself.
    const story = /^word:section:\d+\/(?:header|footer)\//.test(paragraphId);
    let offset = 0;
    return runs.every(({ href: _, ...run }) => {
      const from = offset;
      offset += stringValue(run.text).length;
      if (story && run.field && (offset <= start || from >= end)) return true;
      return isWordTextEditable([run]);
    });
  });
  const patch = (changes: WordRunPatch) => insertionMode
    ? { kind: 'word.setTypingFormat' as const, paragraphId: first.paragraphId, offset: first.start, format: changes }
    : canFormat ? batch(selections.map(({ paragraphId, start, end }) =>
      ({ kind: 'word.setRunFormat', paragraphId, startOffset: start, endOffset: end, format: changes }))) : undefined;
  const uniform = (key: string) => formats.every(item => item[key] === format[key]
    || key.startsWith('glyph') && JSON.stringify(item[key])===JSON.stringify(format[key]));
  const pressed = (key: string) => formats.length > 0 && formats.every(item => item[key] === true);
  // Toggle a mixed bold selection using the first selected character
  // in document order. Keep the toolbar's mixed indicator independent of it.
  const toggle = (key: string) => patch({ [key]: key === 'bold' ? format.bold !== true : !pressed(key) });
  // Resolve offsets only when opening the font dialog or stepping a mixed size.
  function* selectedRuns() {
    for (const {paragraphId,start,end,runs} of selections) {
      let offset=0;
      for (const run of runs) {
        const text=stringValue(run.text), from=offset;
        offset+=text.length;
        const startOffset=Math.max(start,from),endOffset=Math.min(end,offset);
        if (startOffset<endOffset) yield {paragraphId,startOffset,endOffset,
          text:text.slice(startOffset-from,endOffset-from),format:{...run,...object(run.style)}};
        if (offset>=end) break;
      }
    }
  }
  // Apply a relative step to each intersecting run, including partial first and last runs.
  function stepSize(step: 1 | -1) {
    if (!canFormat) return;
    if (insertionMode || uniform('fontSize')) {
      const size = nextSize(format.fontSize, step);
      return size === format.fontSize ? undefined : patch({fontSize: size});
    }
    const commands:WordCommand<'word.setRunFormat'>[]=[];
    for (const {paragraphId,startOffset,endOffset,format} of selectedRuns()) {
      const fontSize=nextSize(format.fontSize,step);
      if (fontSize!==format.fontSize) commands.push({kind:'word.setRunFormat',paragraphId,startOffset,endOffset,format:{fontSize}});
    }
    return batch(commands);
  }
  const underlineStates = formats.map(style=>Boolean(style.underlineStyle && style.underlineStyle !== 'none'));
  const underlined = underlineStates.length > 0 && underlineStates.every(Boolean);
  const mixedUnderline = !underlined && underlineStates.some(Boolean);
  const toggleUnderline = () => patch({underlineStyle:underlined ? 'none' : 'single'});
  const displayFamily = families.every(name => name === families[0]) ? stringValue(families[0]) : undefined;
  return { canFormat, format, formats, selectedRuns, displayFamily, patch, pressed, toggle, uniform, stepSize, underlined, mixedUnderline, toggleUnderline };
}

type LastFormat = { strike:'single'|'double'; script:'superscript'|'subscript'; underlineStyle:string; underlineColor?:string; color:Fields; highlightName:string };
const lastFormats=new WeakMap<WordTools,LastFormat>();
export function lastWordFormat(tools:WordTools):LastFormat {
  let last=lastFormats.get(tools);
  if(!last) {
    last={strike:'single',script:'superscript',underlineStyle:'single',color:{color:'#FF0000',themeColor:null},highlightName:'yellow'};
    lastFormats.set(tools,last);
  }
  return last;
}

export function wordFontControls(tools: WordTools, formatting: ReturnType<typeof wordRunFormatting>, floating = false,
  word: Fields = {}, previewColor?: (color?: string) => void, holdColorTarget?: () => (() => void) | undefined,
  previewFont?: (format?: Fields) => void, typography?: OfficeTypography, split=false, moreUnderlines?:(anchor:HTMLElement)=>void,
  sample?:import('./word-color-sample.js').WordColorSampler) {
  const { canFormat, format, formats, patch, pressed, toggle, uniform } = formatting;
  const submitPatch=(changes:Fields)=>{
    const command=patch(changes);
    if(command)tools.app.act(()=>tools.dispatch(command));
  };
  const mixed = tools.label(['混合', 'Mixed']);
  const valueFor = (key: string) => key === 'fontFamily'
    ? formatting.displayFamily ?? mixed : uniform(key) ? stringValue(format[key]) : mixed;
  const anchor = floating ? 'position' : 'element';
  const themeFonts:WordThemeFontChoice[]=[];
  if (canFormat) {
    const scheme=object(word.themeFonts);
    for (const east of [false,true]) for (const group of ['major','minor']) {
      const faces=object(scheme[group]),scripts=object(faces.scripts);
      const name=stringValue(east ? faces.eastAsia || scripts.Hans || scripts.Hant : faces.latin);
      if(!name)continue;
      const key=east?'eastAsiaFontTheme':'latinFontTheme';
      const usage=tools.label(group==='major'?['标题','Headings']:['正文','Body']);
      const script=tools.label(east?['中文','East Asian']:['西文','Latin']);
      const selected=formats.length>0 && formats.every(run=>{
        if(run[key])return run[key]===group;
        const ref=object(run.fontReferences);
        return east?ref.eastAsiaTheme===group+'EastAsia':ref.asciiTheme===group+'Ascii'&&ref.hAnsiTheme===group+'HAnsi';
      });
      themeFonts.push({name,label:name+' · '+usage+' · '+script,slot:group+(east?'EastAsia':'Latin'),selected,
        apply:()=>submitPatch({[key]:group})});
    }
  }
  const selection = (label: Caption, key: string, options: readonly OfficeOption[], update: (value: string) => Fields) =>
    wordFontCombo(tools, label, key === 'fontSize' ? 'size' : 'family', valueFor(key), options,
      canFormat ? (value,face) => submitPatch({...update(value),...face}) : undefined, holdColorTarget,
      value => previewFont?.(value ? update(value) : undefined), typography, key==='fontFamily'?themeFonts:undefined);
  const family = selection(['字体', 'Font family'], 'fontFamily',
    [...typefaces, ...records(word.fonts).flatMap(font => {
      const name = stringValue(font.name);
      return name && !typefaces.some(([family]) => family === name) ? [[name, [name, name]] as const] : [];
    })], value => ({ fontFamily: value }));
  const size = selection(['字号', 'Font size'], 'fontSize', fontSizes, value => ({ fontSize: Number(value) }));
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
      // The current pen colour is a tool preference. Don't wait for a document
      // change (which may be a no-op) to repaint the adjoining button.
      if (key === 'highlightName' && split && highlight.previousElementSibling instanceof HTMLButtonElement)
        highlight.previousElementSibling.style.setProperty('--word-marker-color', wordHighlightInk(value));
      if(key==='underlineStyle') {
        if (uniform('underlineColor') && typeof format.underlineColor==='string') last.underlineColor=format.underlineColor;
        else delete last.underlineColor;
      }
      action.run?.();
    }};
  }
  function openLineColors() {
    wordColorPalette(tools,word,uniform('underlineColor') ? format.underlineColor : undefined, values=>{
      const underlineColor=stringValue(values.color);
      const addLine=!formatting.underlined && !formatting.mixedUnderline;
      if (addLine) last.underlineStyle='single';
      else if (uniform('underlineStyle')) last.underlineStyle=stringValue(format.underlineStyle);
      last.underlineColor=underlineColor;
      submitPatch({underlineColor,...(addLine?{underlineStyle:'single'}:{})});
    },undefined,holdColorTarget,'underline').open(underline);
  }
  const underline:HTMLButtonElement = tools.menu(['下划线样式', 'Underline style'], 'underline', canFormat
    ? [...quickUnderlines.map(option=>{
      const [style]=option;
      const checked=uniform('underlineStyle') && format.underlineStyle===style;
      return omitUndefined({
        ...pick(option,'underlineStyle'),checked,icon:checked?'check':undefined,
        sample:()=>{
          const swatch=element('span','word-underline-sample','\u00a0'.repeat(18));
          swatch.setAttribute('aria-hidden','true');
          swatch.dataset.underline=style;
          decorateWordRun(swatch,{style,color:''},false,false);
          return swatch;
        },
      });
    }), ...moreUnderlines ? [
      {label:tools.label(['其他下划线…','More underlines…']),run:()=>moreUnderlines(underline)},
      {label:tools.label(['下划线颜色','Underline color']),run:openLineColors},
    ] : []] : [], true, anchor);
  const highlight = tools.menu(split?['文字高亮选项','Highlight options']:['文字高亮', 'Highlight color'], 'highlighter', canFormat
    ? highlightOptions.map(option=>{
      const [key,label] = option;
      return {...pick(option,'highlightName'), sample: () => {
        const chip = element('span','word-highlight-chip');
        chip.dataset.wordHighlight = key;
        chip.style.backgroundColor = wordHighlightInk(key);
        chip.setAttribute('aria-hidden','true');
        chip.title = tools.label(label);
        if (last.highlightName === key) chip.dataset.current = '';
        return chip;
      }};
    }) : [], true, anchor);
  const mixedColor = !uniform('color') || !uniform('themeColor') || !uniform('glyphFill');
  const color = wordColorPicker(tools, word, mixedColor ? undefined : format.glyphFill??format.color,
    canFormat ? values => {
      last.color=values;
      submitPatch(values);
    } : undefined, previewColor, holdColorTarget,split,undefined,format.themeColor,sample);
  if (mixedColor) {
    color.dataset.wordMixedColor = '';
    color.setAttribute('aria-description', tools.label(['混合', 'Mixed']));
  }
  return { family, size, switches, underline, highlight, color };
}

export function wordSelectionFormatBar(tools: WordTools, ranges: WordFormatRange[], word: Fields, actions: {
  ribbon: WordTools; copy: () => void; cut?: () => void; paste?: () => void; options: (anchor: HTMLElement) => void;
  available?: Promise<boolean | undefined>; paint?: () => void; typography?: OfficeTypography;
  previewFont: (format?: Fields) => void; previewColor: (color?: string) => void; hold: () => (() => void) | undefined;
}): HTMLElement | undefined {
  const formatting = wordRunFormatting(ranges);
  if (!formatting.canFormat) return;
  // Quick commands capture a range. Pen settings belong to the document view.
  const last = lastWordFormat(actions.ribbon);
  lastFormats.set(tools, last);
  const { family, size, switches, underline, highlight, color } = wordFontControls(tools, formatting, true, word,
    actions.previewColor, actions.hold, actions.previewFont, actions.typography, true);
  const styles = tools.menu(['段落样式', 'Paragraph style'], 'heading', wordParagraphStyles(word).map(([styleId, caption]) =>
    tools.item(caption, batch(ranges.map(({ paragraph }) => ({
      kind: 'word.setParagraphFormat', paragraphId: stringValue(paragraph?.id), paragraphFormat: { styleId: styleId || null },
    }))))), true, 'position');
  const toolbar = element('div', 'word-selection-toolbar');
  toolbar.setAttribute('role', 'toolbar');
  toolbar.setAttribute('aria-label', tools.label(['选区格式栏', 'Selection formatting']));
  function pair(main: HTMLButtonElement, arrow: HTMLButtonElement) {
    const slot = element('span', 'word-mini-pair');
    slot.append(main, arrow);
    return slot;
  }
  const compact = { compact: true };
  const first = element('div', 'word-mini-row'), second = element('div', 'word-mini-row');
  const paste = tools.action(['粘贴','Paste'], 'clipboard-paste', () => actions.paste?.(), { ...compact, disabled: !actions.paste });
  const options = tools.action(['粘贴选项','Paste options'], 'chevron-down', actions.options, { ...compact, disabled: !actions.paste });
  options.setAttribute('aria-haspopup','menu');
  void actions.available?.then(available => {
    if (available !== false || !toolbar.isConnected) return;
    paste.disabled = options.disabled = true;
    paste.title = options.title = tools.label(['剪贴板中没有此处可用的内容。','No compatible clipboard data is available.']);
  });
  first.append(tools.action(['复制','Copy'],'copy',actions.copy,compact), pair(paste, options), family, size,
    tools.command(['增大字号','Grow font'],'a-arrow-up',formatting.stepSize(1),compact),
    tools.command(['减小字号','Shrink font'],'a-arrow-down',formatting.stepSize(-1),compact));
  const line = tools.command(['下划线','Underline'],'underline',formatting.underlined ? formatting.toggleUnderline()
    : formatting.patch({underlineStyle:last.underlineStyle,...(last.underlineColor ? {underlineColor:last.underlineColor} : {})}),
    {...compact,pressed:formatting.underlined});
  if (formatting.mixedUnderline) line.setAttribute('aria-pressed','mixed');
  const mark = tools.command(['文字高亮','Highlight color'],'highlighter',formatting.patch({highlightName:last.highlightName}),compact);
  mark.style.setProperty('--word-marker-color',wordHighlightInk(last.highlightName));
  const ink = tools.command(['字体颜色','Font color'],'type',formatting.patch(last.color),compact);
  ink.classList.add('office-color','word-color-trigger');
  ink.style.setProperty('--office-swatch',solidColor(last.color.color)||'var(--word-paper-ink)');
  second.append(tools.action(['剪切','Cut'],'scissors',()=>actions.cut?.(),{...compact,disabled:!actions.cut}),
    tools.action(['格式刷','Format painter'],'paintbrush',()=>actions.paint?.(),{...compact,disabled:!actions.paint}),
    ...switches.slice(0,2),pair(line,underline),pair(mark,highlight),pair(ink,color));
  if (!object(object(word.settings).documentProtection).enforcement) {
    const properties = ranges.map(({paragraph})=>object(paragraph?.paragraphFormat));
    const paragraph = (paragraphFormat:Fields) => batch(ranges.map(({paragraph})=>({
      kind:'word.setParagraphFormat', paragraphId:stringValue(paragraph?.id), paragraphFormat,
    })));
    second.append(tools.menu(['行距','Line spacing'],'move-vertical',['1.0','1.5','2.0','2.5','3.0'].map(value=>({
      ...tools.item([value,value],paragraph({lineSpacing:Number(value),lineRule:'auto'})),
      checked:properties.every(p=>(p.lineRule??'auto')==='auto' && (p.lineSpacing??1)===Number(value)),
    })),true,'position'), tools.menu(['对齐方式','Alignment'],'align-left',alignments.map(([alignment,caption,glyph])=>({
      ...tools.item(caption,paragraph({alignment}),glyph),checked:properties.every(p=>(p.alignment??'left')===alignment),
    })),true,'position'), styles);
  }
  second.append(...switches.slice(2));
  toolbar.append(first,second);
  for (const control of toolbar.querySelectorAll<HTMLButtonElement>('button')) control.title = control.getAttribute('aria-label') ?? '';
  toolbar.addEventListener('mousedown', event => event.preventDefault());
  return toolbar;
}

export function wordTextFormatMenu(tools: WordTools, ranges: WordFormatRange[]) {
  const formatting = wordRunFormatting(ranges);
  return formatting.canFormat ? [
    ...emphasis.map(([key, caption, glyph]) => ({
      ...tools.item(caption, formatting.toggle(key), glyph), checked: formatting.pressed(key),
    })),
    tools.item(['清除文字格式', 'Clear text formatting'], formatting.patch({ clear: true }), 'eraser'),
  ] : [];
}
