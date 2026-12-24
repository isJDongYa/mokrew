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
import type { WordDocumentEditCommand, WordCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { docxParagraphLeading } from '@mokrew/docx-shared/reflow';
import { wordDisplayedInsets } from './word/render/word-paragraph-width.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTab } from '@mokrew/document/ui/office-ribbon';
import type { WordMarkOptions } from './word-formatting-marks.js';

type LayoutState = { id: string; block: Fields; siblings: Fields[]; selected: Fields[]; word: Fields; grid: boolean;
  storyCommand?: WordCommand<'word.editPageStory'> };
type Side = 'spaceBefore' | 'spaceAfter' | 'leftIndent' | 'rightIndent' | 'firstLineIndent' | 'hangingIndent';
const labels: Record<Side, Caption> = {
  spaceBefore: ['段前距','Space before'], spaceAfter: ['段后距','Space after'],
  leftIndent: ['整体左缩进','Left indent'], rightIndent: ['右缩进','Right indent'],
  firstLineIndent: ['首行缩进','First line indent'], hangingIndent: ['悬挂缩进','Hanging indent'],
};
const alignment = [
  ['left','左对齐','Left','align-left'], ['center','居中','Center','align-center'],
  ['right','右对齐','Right','align-right'], ['justify','两端对齐','Justify','align-justify'],
  ['distribute','分散对齐','Distributed','move-horizontal'],
] as const;

function measureParagraph(block:Fields,paragraph?:HTMLElement) {
  const props = object(block.paragraphFormat);
  const rtl = props.bidi === true;
  const size = numeric(records(block.runs)[0]?.fontSize) || 11;
  const {start:left,end:right,first,startKey:start,endKey:end}=wordDisplayedInsets(props,size,paragraph);
  const leading = docxParagraphLeading(props,size);
  const signed = (n:number) => n < 0 ? {hangingIndent:-n} : {firstLineIndent:n};
  const key = (side:Side) => side==='leftIndent' ? rtl?end:start : side==='rightIndent' ? rtl?start:end : side;
  const value = (side:Side) => {
    if (side==='firstLineIndent') return first;
    if (side==='hangingIndent') return left;
    if(side==='leftIndent')return rtl?right:left;
    if(side==='rightIndent')return rtl?left:right;
    if (side.startsWith('space') && typeof props[side+'Lines']==='number') return numeric(props[side+'Lines'])*leading;
    return numeric(props[key(side)]);
  };
  const format = (side:Side,n:number):Fields => {
    if (side==='firstLineIndent') return signed(n);
    if (side==='hangingIndent') return {[start]:n,...signed(left+first-n)};
    return {[key(side)]:n};
  };
  return {rtl, first, start:left, value, format};
}

export function wordStylePriorityOrder(word: Fields) {
  const method = object(object(word.settings).values).stylePaneSortMethod;
  return method === 'priority' || method === '0001';
}

export function wordStylePriority(style?: Fields) {
  return typeof style?.priority === 'number' ? style.priority : Infinity;
}

export function wordStyleShortcuts(word: Fields): { id: string; name: string; level?: number; format: Fields }[] {
  const definitions = records(object(word.styleSheet).styles);
  const styles = records(word.styles).filter(item => item.type === 'paragraph' && item.id).flatMap(item => {
    const definition = definitions.find(style => style.id === item.id);
    if (definition?.hidden === true || definition?.locked === true) return [];
    const id = stringValue(item.id), name = stringValue(item.name) || id;
    const match = /^(?:heading|标题)\s*([1-9])$/iu.exec(name) ?? /^heading([1-9])$/iu.exec(id);
    const level = match ? Number(match[1]) - 1 : typeof item.outlineLevel === 'number' ? item.outlineLevel : undefined;
    return [{ id, name, ...optionalField('level', level), format: object(definition?.runFormat) }];
  });
  if (wordStylePriorityOrder(word)) {
    const priorities=new Map(definitions.map(item=>[item.id,wordStylePriority(item)]));
    return styles.sort((a,b)=>(priorities.get(a.id)??Infinity)-(priorities.get(b.id)??Infinity));
  }
  const rank = (item: typeof styles[number]) => /^(?:normal|正文)$/iu.test(item.name) || item.id === 'Normal' ? -1 : item.level ?? 10;
  return styles.sort((a,b) => rank(a) - rank(b));
}

type StyleSample = ReturnType<typeof wordStyleShortcuts>[number];

export function wordStylePreview(style: StyleSample, definitions: Map<string,Fields>) {
  let definition = definitions.get(style.id);
  let format = style.format;
  let level = definition?.outlineLevel;
  const visited = new Set<string>([style.id]);
  while (definition?.basedOn) {
    const parent = stringValue(definition.basedOn);
    if (visited.has(parent)) break;
    visited.add(parent);
    const ancestor = definitions.get(parent);
    if (ancestor?.type !== definition.type) break;
    definition = ancestor;
    format = {...object(definition?.runFormat),...format};
    level ??= definition?.outlineLevel;
  }
  return {format,level};
}

export function wordStyleLabels(tools: WordTools, definitions: Map<string, Fields>) {
  // A custom outline at level 2 or 3 must not displace a built-in heading.
  function rank(style: StyleSample) {
    const def = definitions.get(style.id);
    if (def?.customStyle || def?.type==='character') return 10;
    if (style.id === 'Normal' || /^(?:normal|正文)$/iu.test(style.name)) return 0;
    const match = /^heading([1-9])$/iu.exec(style.id) ?? /^(?:heading|标题)\s*([1-9])$/iu.exec(style.name);
    return match ? Number(match[1]) : 10;
  }
  const builtins:Record<string,Caption> = {
    DefaultParagraphFont:['默认段落字体','Default Paragraph Font'], Strong:['重点','Strong'], Emphasis:['强调','Emphasis'],
    Title:['标题','Title'], Subtitle:['副标题','Subtitle'], Caption:['题注','Caption'], Header:['页眉','Header'], Footer:['页脚','Footer'],
    MacroText:['宏文本','Macro Text'], BodyText:['正文文本','Body Text'], List:['列表','List'],
    ListBullet:['列表项目符号','List Bullet'], ListNumber:['列表编号','List Number'], ListContinue:['列表接续','List Continue'],
  };
  // Keep the document's order within each group, including user-defined
  // styles. Localize built-in names only if the author has not renamed them.
  function card(style: StyleSample) {
    const def = definitions.get(style.id);
    const level = rank(style);
    const id = style.id.replace(/\d+$/u,'');
    const standard = !def?.customStyle && style.name.replace(/\s+/gu,'').toLowerCase()===style.id.toLowerCase();
    const caption = standard && Object.hasOwn(builtins,id) && builtins[id];
    const name = !level && /^(?:normal|正文)$/iu.test(style.name) ? tools.label(['正文','Normal']) :
      level<10 && /^(?:heading|标题)\s*[1-9]$/iu.test(style.name) ? tools.label(['标题 '+level,'Heading '+level]) :
      caption ? tools.label(caption)+(id===style.id?'':' '+style.id.slice(id.length)) : style.name;
    let order = level;
    if (def?.type==='character') order = def.default ? 11 : caption ? 12 : 14;
    else if (level===10 && def?.quickFormat && !def.customStyle && !caption) order = def.semiHidden ? 15 : 13;
    return {...style,name,order};
  }
  return {rank,card};
}

const wordStylePages = new WeakMap<WordTools,{id:string;page:number;size:number}>();
export function wordStyleStrip(tools: WordTools, word: Fields, current: string, apply?: (value: string) => void,
  update?: (anchor: HTMLElement) => void, gallery?: HTMLElement, character?: { current?: string; apply?: (id: string|null) => void }) {
  const strip = element('div', 'word-quick-styles');
  const definitions = new Map(records(object(word.styleSheet).styles).map(style => [stringValue(style.id),style]));
  const paragraphs = wordStyleShortcuts(word);
  const used = new Set(records(word.blocks).map(block => block.styleId));
  const {rank,card} = wordStyleLabels(tools,definitions);
  // Leave unused, semi-hidden deeper headings in the full gallery. A linked
  // character companion is already represented by its paragraph style.
  const choices = paragraphs.filter(style => {
    const level = rank(style), definition = definitions.get(style.id);
    return level<=4 || level===10 || !definition?.semiHidden || current===style.id ||
      definition.unhideWhenUsed && used.has(style.id);
  });
  for (const [id,style] of definitions) {
    if (!id || style.type!=='character' || style.hidden || style.locked || style.duplicateId || style.link || style.linkedStyle) continue;
    if (!style.default && !style.quickFormat) continue;
    choices.push({id,name:stringValue(style.name) || id,format:object(style.runFormat)});
  }
  if (!choices.length) return { control:gallery };
  const byPriority = wordStylePriorityOrder(word);
  const cards = choices.map(card).sort((a,b) => byPriority
    ? wordStylePriority(definitions.get(a.id)) - wordStylePriority(definitions.get(b.id))
    : a.order - b.order);
  const seen = new Set<string>();
  for (const card of cards) {
    if (seen.has(card.name)) card.name+=' ('+card.id+')';
    seen.add(card.name);
  }
  const samples = element('div','word-style-samples');
  const pages = element('div','word-style-pages');
  const last = wordStylePages.get(tools);
  let pageSize = last?.size ?? 5;
  const selected = character?.current && cards.some(item => item.id===character.current) ? character.current : current;
  const active = cards.findIndex(item => item.id === selected);
  let page = 0;
  const previous = button(tools.label(['上一组样式','Previous styles']), () => show(page-1), 'chevron-up');
  const next = button(tools.label(['下一组样式','Next styles']), () => show(page+1), 'chevron-down');
  pages.append(previous, next);
  if (gallery) {
    gallery.classList.add('word-icon-only');
    pages.append(gallery);
  }
  strip.append(samples,pages);
  function show(index: number) {
    page = Math.max(0, Math.min(Math.ceil(cards.length / pageSize) - 1, index));
    wordStylePages.set(tools,{id:selected,page,size:pageSize});
    previous.disabled = !page;
    next.disabled = (page+1)*pageSize >= cards.length;
    samples.style.minWidth = pageSize<5 ? (pageSize*(pageSize===4 ? 92 : 80)-2)+'px' : '';
    const visible = cards.slice(page*pageSize,(page+1)*pageSize);
    samples.replaceChildren(...visible.map(tileFor));
  }
  function tileFor(style: typeof cards[number]) {
    const {name} = style;
    const definition = definitions.get(style.id);
    const isCharacter = definition?.type==='character';
    const reset = isCharacter && definition?.default === true;
    const tile = button(name, () => isCharacter ? character?.apply?.(reset ? null : style.id) : apply?.(style.id));
    if (pageSize<5) tile.style.width = pageSize===4 ? '90px' : '78px';
    tile.dataset.wordStyleKind = isCharacter ? 'character' : 'paragraph';
    const {format,level} = wordStylePreview(style,definitions);
    const size = numeric(format.fontSize);
    const family = stringValue((/\p{Script=Han}/u.test(name) && format.eastAsiaFont) || format.fontFamily);
    const outline = isCharacter ? tools.label(['字符样式','Character style']) : typeof level === 'number' && level < 9
      ? tools.label(['大纲级别 '+(level+1),'Outline level '+(level+1)]) : tools.label(['正文文本','Body text']);
    const details = [family,size && tools.label([size+' 磅',size+' pt']),outline].filter(Boolean).join(' · ');
    tile.title = name+' · '+details;
    tile.setAttribute('aria-description',details);
    tile.setAttribute('aria-pressed', String(selected === style.id));
    tile.disabled = !(isCharacter ? character?.apply : apply);
    tile.dataset.wordStyleTile = style.id;
    if (!isCharacter && selected === style.id && apply && update) {
      tile.setAttribute('aria-haspopup','menu');
      tile.title += ' · ' + tools.label(['右键根据选区更新样式','Right-click to update from selection']);
      tile.addEventListener('contextmenu', event => { event.preventDefault(); event.stopPropagation(); update(tile) });
      tile.addEventListener('keydown', event => {
        if (event.key === 'F10' && event.shiftKey) { event.preventDefault(); update(tile) }
      });
    }
    tile.addEventListener('pointerdown', event => event.preventDefault());
    if (family) tile.style.fontFamily = family;
    if (format.italic) tile.style.fontStyle = 'italic';
    if (format.bold) tile.style.fontWeight = '700';
    const color = stringValue(format.color);
    if (/^#?[a-f0-9]{6}$/iu.test(color)) tile.style.color = '#' + color.replace(/^#/u, '');
    tile.style.fontSize = Math.max(11, Math.min(21, size || 13)) + 'px';
    return tile;
  }
  show(last?.id===selected?last.page:Math.floor(active / pageSize));
  strip.setAttribute('aria-label', tools.label(['常用样式','Quick styles']));
  return { control:strip, fit(width:number) {
    const count = width < 1480 ? 2 : width < 1560 ? 3 : width < 1680 ? 4 : 5;
    if (count === pageSize) return;
    const offset = active >= 0 ? active : page * pageSize;
    pageSize = count;
    show(Math.floor(offset / count));
  }};
}

// The controls are siblings of the editor. They never become editable content, copied text or printed marks.
export function createWordParagraphLayout(host: HTMLElement, root: HTMLElement, tools: WordTools, signal: AbortSignal,
  refresh: (activate: boolean) => void, go: (id: string) => void,
  reserveSelectionBand: (paragraph: HTMLElement, grip: HTMLElement) => void, marks: () => WordMarkOptions) {
  const caption: Caption = ['段落布局', 'Paragraph layout'];
  const layer = element('div', 'word-paragraph-overlay');
  layer.hidden = true;
  let state: LayoutState | undefined;
  let active = false;
  let request = 0;
  let cancelDrag: (() => void) | undefined;
  const label = (name: Caption) => tools.label(name);
  const close = () => {
    cancelDrag?.();
    if (!active) return;
    active = false;
    layer.hidden = true;
    refresh(false);
    root.focus({ preventScroll:true });
  };
  const start = () => {
    if (!state) return;
    tools.app.popups.close();
    active = true;
    refresh(true);
  };
  const patch = (values: Fields) => {
    if (!state) return;
    const targets = state.selected.length ? state.selected : [state.block];
    const commands:WordDocumentEditCommand[] = state.storyCommand ? [{...state.storyCommand,paragraphFormat:values}]
      : targets.map(p => ({ kind:'word.setParagraphFormat' as const, paragraphId:stringValue(p.id), paragraphFormat:values }));
    tools.app.act(async () => {
      await tools.dispatch(commands.length===1 ? itemAt(commands, 0) : {kind:'document.batch', commands});
      schedule();
    });
  };
  const grip = button(label(['段落快捷操作','Paragraph quick actions']), () => {
    if (!state) return;
    const target = state.id;
    const strip = element('div', 'menu word-paragraph-actions');
    const styles = wordStyleShortcuts(state.word);
    const change = (format: Fields) => {
      tools.app.popups.close();
      if (target === state?.id) patch(format);
    };
    for (const level of [-1,0,1,2,3]) {
      const style = styles.find(item => level === -1 ? item.id === 'Normal' || /^(normal|正文)$/iu.test(item.name) : item.level === level);
      const key = level < 0 ? 'T' : 'H' + (level + 1);
      const chip = button(key, () => change(style ? { styleId:style.id } : { outlineLevel:level < 0 ? 9 : level }));
      chip.dataset.hint = style?.name ?? (level < 0 ? label(['正文','Body text']) : label(['大纲级别','Outline level']) + (level + 1));
      chip.setAttribute('aria-pressed', String(level===-1 && !state.block.styleId && state.block.outlineLevel===undefined ||
        (style ? state.block.styleId === style.id : state.block.outlineLevel === level)));
      strip.append(chip);
    }
    for (const [id,zh,en,glyph] of alignment) {
      const chip = button(label([zh,en]), () => change({alignment:id}), glyph, 'icon-button');
      chip.setAttribute('aria-pressed', String((object(state.block.paragraphFormat).alignment ?? (object(state.block.paragraphFormat).bidi ? 'right' : 'left')) === id));
      strip.append(chip);
    }
    strip.append(button(label(caption), start));
    strip.addEventListener('pointerdown', event => event.preventDefault());
    tools.app.popups.toolbar(() => state?.id === target && grip.isConnected && !layer.hidden ? grip.getBoundingClientRect() : undefined,
      strip, undefined, grip, root);
  }, 'grip-vertical', 'word-paragraph-grip');
  const layout = button(label(caption),start,'align-left','word-paragraph-layout-button');
  const band = element('div','word-paragraph-band');
  const otherBands:HTMLElement[] = [];
  const fragmentsOf = (id:string) => [...root.querySelectorAll<HTMLElement>('p[data-paragraph="' + CSS.escape(id) + '"]')]
    .filter(p=>!p.closest('[data-word-repeated-header], [hidden]'));
  const exit = button(label(['关闭段落布局','Close paragraph layout']),close,'x','word-layout-exit');
  const value = element('output','word-layout-value');
  value.hidden = true;
  layer.append(grip, layout, band, exit, value);
  layer.addEventListener('pointerdown', event => event.preventDefault());
  function anchor() {
    if (!state) return;
    const view = root.getBoundingClientRect();
    const fragments = fragmentsOf(state.id);
    const visible = fragments.filter(node => {
      const r = node.getBoundingClientRect();
      return r.height && r.bottom > view.top && r.top < view.bottom && r.right > view.left && r.left < view.right;
    });
    const focus=root.ownerDocument.getSelection()?.focusNode;
    return visible.find(node=>focus && node.contains(focus)) ??
      visible.find(node => node.classList.contains('office-active-object')) ?? visible[0];
  }
  const handles = new Map<Side,HTMLButtonElement>();
  const vals = () => object(state?.block.paragraphFormat);
  for (const side of ['spaceBefore','spaceAfter','leftIndent','rightIndent','firstLineIndent','hangingIndent'] as const) {
    const vertical = side.startsWith('space');
    const handle = button(label(labels[side]), () => undefined, undefined, 'word-layout-grip');
    handle.replaceChildren();
    handle.dataset.wordLayoutHandle = side;
    handles.set(side,handle);
    layer.append(handle);
    handle.addEventListener('keydown', event => {
      const direction = ['ArrowDown','ArrowRight'].includes(event.key) ? 1 : ['ArrowUp','ArrowLeft'].includes(event.key) ? -1 : 0;
      if (!direction) return;
      event.preventDefault();
      if (!state) return;
      const measure = measureParagraph(state.block,anchor());
      const reverse = side==='rightIndent' || measure.rtl && (side==='firstLineIndent'||side==='hangingIndent');
      const next = measure.value(side) + direction * (reverse?-1:1) * (event.shiftKey?10:1);
      patch(measure.format(side,Math.max(side==='firstLineIndent'?-measure.start:0,next)));
    });
    handle.addEventListener('pointerdown', event => {
      const paragraph = anchor();
      if (!paragraph || !state || event.button !== 0) return;
      event.preventDefault();
      cancelDrag?.();
      const measure = measureParagraph(state.block,anchor());
      const startValue = measure.value(side);
      const fragments = fragmentsOf(state.id).map(p=>({p,indent:p.style.textIndent,left:p.style.marginLeft,right:p.style.marginRight,
        start:p.style.marginInlineStart,end:p.style.marginInlineEnd}));
      const following = vertical ? [...paragraph.parentElement?.children ?? []].filter((item): item is HTMLElement =>
        item instanceof HTMLElement && item.matches('p[data-paragraph],table[data-word-table]') &&
        (item === paragraph ? side === 'spaceBefore' : Boolean(paragraph.compareDocumentPosition(item) & Node.DOCUMENT_POSITION_FOLLOWING)))
        .map(node => ({node, translate:node.style.translate})) : [];
      const bounds = paragraph.getBoundingClientRect();
      const scale = bounds.width / Math.max(1,paragraph.offsetWidth) / .75;
      const max = vertical ? 720 : Math.max(startValue, bounds.width / scale - 8 + startValue);
      const start = vertical ? event.clientY : event.clientX;
      const reverse = side === 'rightIndent' || measure.rtl && (side==='firstLineIndent'||side==='hangingIndent') ? -1 : 1;
      const controller = new AbortController();
      const opts = { signal:controller.signal };
      const owner = state.id;
      let result = startValue;
      handle.setPointerCapture(event.pointerId);
      const preview = (e: PointerEvent) => {
        if (e.pointerId !== event.pointerId) return;
        const delta = (vertical ? e.clientY : e.clientX) - start;
        result = Math.min(max,Math.max(side==='firstLineIndent'?-measure.start:0,Math.round((startValue + reverse * delta / scale) * 20) / 20));
        const offset = (result - startValue) * scale * reverse;
        handle.style.translate = vertical ? '0 ' + offset + 'px' : offset + 'px 0';
        if (vertical) {
          for (const {node} of following) node.style.translate = '0 ' + offset / (scale*.75) + 'px';
          band.style.paddingBottom = side === 'spaceAfter' ? Math.max(0,offset) + 'px' : '';
          band.style.transform = side === 'spaceBefore' ? 'translateY(' + offset + 'px)' : '';
        } else {
          for (const {p} of fragments) {
            if (side === 'firstLineIndent' || side === 'hangingIndent') {
              if (!p.dataset.wordFragmentStart) p.style.textIndent = (side==='firstLineIndent'?result:measure.first+measure.start-result)+'pt';
            }
            if (side === 'hangingIndent') p.style.marginInlineStart=result+'pt';
            if (side === 'leftIndent' || side === 'rightIndent') {
              if ((side==='rightIndent')===measure.rtl) p.style.marginInlineStart=result+'pt';
              else p.style.marginInlineEnd=result+'pt';
            }
          }
        }
        value.hidden = false;
        value.textContent = label(labels[side]) + ' ' + result.toFixed(1) + ' pt';
        value.style.left = Math.max(0,e.clientX - layer.getBoundingClientRect().left - 40) + 'px';
        value.style.top = Math.max(0,e.clientY - layer.getBoundingClientRect().top - 32) + 'px';
      };
      const cancel = () => {
        controller.abort();
        cancelDrag = undefined;
        if (handle.hasPointerCapture(event.pointerId)) handle.releasePointerCapture(event.pointerId);
        handle.style.translate = '';
        if (!vertical) for(const {p,indent,left,right,start,end} of fragments) Object.assign(p.style,
          {textIndent:indent,marginLeft:left,marginRight:right,marginInlineStart:start,marginInlineEnd:end});
        for (const {node,translate} of following) node.style.translate = translate;
        band.style.paddingBottom = band.style.transform = '';
        value.hidden = true;
        schedule();
      };
      cancelDrag = cancel;
      handle.addEventListener('pointermove',preview,opts);
      handle.addEventListener('pointerup', e => {
        if (e.pointerId !== event.pointerId) return;
        preview(e);
        cancel();
        if (state?.id === owner && Math.abs(result-startValue) > .01) patch(measure.format(side,result));
      },opts);
      handle.addEventListener('lostpointercapture',cancel,opts);
      handle.addEventListener('pointercancel',cancel,opts);
      window.addEventListener('blur',cancel,opts);
    });
  }
  const locate = (item: HTMLElement, x: number, y: number) => {
    item.style.left = Math.round(x) + 'px';
    item.style.top = Math.round(y) + 'px';
  };
  function paint() {
    request = 0;
    if (cancelDrag) return;
    const paragraph = anchor();
    // Headers and footers carry their own margin button on the active sheet.
    layer.hidden = !paragraph || (!!state?.storyCommand && !active);
    if (layer.hidden || !paragraph || !state) return;
    const view = root.getBoundingClientRect();
    if (!layer.isConnected) host.append(layer);
    const parent = layer.offsetParent?.getBoundingClientRect() ?? host.getBoundingClientRect();
    locate(layer,view.left-parent.left,view.top-parent.top);
    layer.style.width = root.clientWidth + 'px';
    layer.style.height = root.clientHeight + 'px';
    const box = paragraph.getBoundingClientRect();
    const x = box.left-view.left, y = box.top-view.top, right = x+box.width, bottom = y+box.height;
    const mid = x + box.width / 2;
    const scale = box.width / Math.max(1,paragraph.offsetWidth) / .75;
    const measure = measureParagraph(state.block,paragraph);
    const extra = active ? fragmentsOf(state.id).filter(p=>p!==paragraph && p.getClientRects().length) : [];
    while (otherBands.length>extra.length) otherBands.pop()?.remove();
    for (const [i,node] of extra.entries()) {
      const mark = otherBands[i] ??= element('div','word-paragraph-band');
      if (!mark.isConnected) layer.prepend(mark);
      const rect=node.getBoundingClientRect();
      locate(mark,rect.x-view.x,rect.y-view.y);
      mark.style.width=rect.width+'px';
      mark.style.height=rect.height+'px';
    }
    grip.hidden = active || !marks().marginShown('grip');
    layout.hidden = active || !marks().marginShown('layout');
    // Keep the cell's entry point outside the row-selection band and resize handles.
    const table = paragraph.closest('table');
    const fold = paragraph.querySelector<HTMLElement>('[data-word-paper-heading-toggle]')?.getBoundingClientRect();
    // Both the disclosure and the list marker can extend into the hanging indent.
    const marker = !table && paragraph.querySelector<HTMLElement>('.word-list-marker')?.getBoundingClientRect();
    const edge = table ? table.getBoundingClientRect().left - view.left - 55 :
      Math.min(x - 33, fold?.width ? fold.left - view.left - 24 : Infinity,
        marker && marker.width ? marker.left - view.left - 24 : Infinity);
    const flow = !table && paragraph.closest('.word-section-flow');
    let handleX = edge;
    if (flow && [...flow.querySelectorAll<HTMLElement>(':scope > .word-section-column-divider')].some(divider=>{
      const r = divider.getBoundingClientRect();
      return edge + view.left < r.right + 2 && edge + view.left + 21 > r.left - 2;
    })) {
      // Leave the entire gutter available for resizing, including narrow inner columns.
      const band = flow.getBoundingClientRect();
      const start=band.left-view.left-33, end=band.right-view.left+10;
      handleX=end+22<=root.clientWidth && (start<1 || mid>(band.left+band.right)/2-view.left) ? end : start;
    }
    locate(grip, Math.max(1, handleX), y);
    if (table?.hasAttribute('data-word-floating-table')) {
      // Text can flow on either side of a floating table. Use the paper margin.
      const page = table.closest<HTMLElement>('.office-page');
      if (!page) return;
      const rect = page.getBoundingClientRect();
      const factor = rect.width / Math.max(1,page.offsetWidth);
      const left = rect.left - view.left + parseFloat(getComputedStyle(page).paddingLeft)*factor - 28;
      const right = rect.right - view.left - parseFloat(getComputedStyle(page).paddingRight)*factor + 6;
      locate(grip, Math.max(1,Math.min(root.clientWidth-22,left<1 ? right : left)),y);
    } else if (marker && (handleX < 1 || handleX + 22 > root.clientWidth)) {
      // Horizontal scrolling can leave neither paper margin visible. Use empty space
      // after the actual line, or hide the grip while the line fills the entire viewport.
      const line = document.createRange();
      line.selectNodeContents(paragraph);
      let end = marker.right;
      for (const rect of line.getClientRects()) {
        if (rect.bottom > box.top && rect.top < box.top + 22) end = Math.max(end, rect.right);
      }
      const outer = end - view.left + 6;
      if (outer >= 1 && outer + 22 <= root.clientWidth) locate(grip, outer, y);
      else grip.hidden = true;
    } else if ((table || fold) && edge < 1) {
      const outer = table ? table.getBoundingClientRect().right - view.left + 18 : right + 4;
      locate(grip, Math.min(root.clientWidth - 22, outer), y);
    }
    if (!table && !grip.hidden) reserveSelectionBand(paragraph, grip);
    if (!layout.hidden) {
      // Stay on the outer side of the grip, clear of text, resize handles and column dividers.
      const group = flow || table || paragraph;
      const bounds = group.getBoundingClientRect();
      const gx = parseFloat(grip.style.left);
      const left = Math.min(gx - 23, bounds.left - view.left - 56);
      const right = Math.max(gx + 23, bounds.right - view.left + 10);
      if (left >= 1) locate(layout,left,y);
      else if (right+22 <= root.clientWidth) locate(layout,right,y);
      else layout.hidden=true;
    }
    for (const item of [exit,band,...handles.values()]) item.hidden = !active;
    if (!active) return;
    locate(band,x,y);
    band.style.width = box.width + 'px';
    band.style.height = box.height + 'px';
    locate(exit, Math.min(root.clientWidth-22,right+4), y-15);
    for (const [side,handle] of handles) {
      const v = measure.value(side);
      handle.title = label(labels[side]) + ' ' + v.toFixed(1) + ' pt';
      if (side === 'spaceAfter') locate(handle,mid,bottom + 3);
      if (side === 'spaceBefore') locate(handle,mid,y - 3);
      if (side === 'firstLineIndent') locate(handle,measure.rtl ? right-v*scale : x+v*scale,y - 5);
      if (side === 'hangingIndent') locate(handle,measure.rtl ? right : x,bottom + 5);
      if (side === 'leftIndent') locate(handle,x-7,(y+bottom)/2);
      if (side === 'rightIndent') locate(handle,right+7,(y+bottom)/2);
    }
  }
  function schedule() {
    if (!request && !signal.aborted) request = requestAnimationFrame(paint);
  }
  const observer = new ResizeObserver(schedule);
  observer.observe(root);
  root.addEventListener('scroll',schedule,{signal,capture:true});
  host.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || !active || event.isComposing || event.defaultPrevented ||
        event.target instanceof HTMLInputElement || event.target instanceof HTMLSelectElement) return;
    event.preventDefault();
    event.stopPropagation();
    if (cancelDrag) cancelDrag(); else close();
  },{signal,capture:true});
  signal.addEventListener('abort',() => {
    cancelDrag?.();
    cancelAnimationFrame(request);
    observer.disconnect();
    layer.remove();
  },{once:true});
  return {
    startStory() { if (state?.storyCommand) start() },
    leave() { if (active) close() },
    update(next?: LayoutState): OfficeTab | undefined {
      if (Boolean(next?.storyCommand)!==Boolean(state?.storyCommand)) active=false;
      if (state?.id !== next?.id) {
        cancelDrag?.();
        // Disarm the old hit area until the new paragraph has been measured.
        layer.hidden = true;
      }
      state = next;
      schedule();
      if (!state) active = false;
      if (!state || !active) return;
      const {id,block,siblings,grid} = state;
      const adjacent = siblings.filter(item => item.type === 'paragraph');
      const index = adjacent.findIndex(item => item.id === id);
      const progress = element('span','word-layout-progress',label([
        '第 '+(index+1)+' / '+adjacent.length+' 段', 'Paragraph '+(index+1)+' of '+adjacent.length,
      ]));
      progress.setAttribute('role','status');
      progress.dataset.wordLayoutParagraph = id;
      const nav = (by: number, name: Caption) => {
        const other = adjacent[index+by];
        return tools.action(name,by === 1 ? 'chevron-down' : 'chevron-up',() => go(stringValue(other?.id)),{disabled:!other});
      };
      const props = vals();
      const measure = measureParagraph(block,anchor());
      const bindNumber = (node:HTMLInputElement, change:(value:number)=>Fields) => {
        const original = node.value;
        node.addEventListener('keydown',event=>{
          if (event.isComposing || !['Escape','Enter'].includes(event.key)) return;
          event.preventDefault();
          event.stopPropagation();
          if (event.key === 'Escape') node.value = original;
          node.blur();
        });
        node.addEventListener('change',()=>{
          if (!active || state?.id !== id || !node.value || !node.checkValidity()) { node.value=original; return }
          if (original === '' || Number(original)!==node.valueAsNumber) patch(change(node.valueAsNumber));
        });
      };
      const distance = (side:Side) => {
        const node = input(label(labels[side])+' (pt)',String(Number(measure.value(side).toFixed(2))),'number');
        node.className = 'word-layout-distance';
        node.step='any';
        node.min=side==='firstLineIndent'?String(-measure.start):'0';
        node.max=side.startsWith('space')?'720':'1584';
        bindNumber(node,n=>measure.format(side,n));
        const row=element('label','word-layout-number',label(labels[side]));
        row.append(node);
        return row;
      };
      const spacing = props.lineRule === 'auto' || !props.lineRule ? numeric(props.lineSpacing) || 1 : 1;
      const amount = input(label(['多倍行距','Multiple line spacing']),String(Math.round(spacing*100)/100),'number');
      const mixed = new Set(state.selected.map(p => {
        const format = object(p.paragraphFormat);
        return [format.lineRule ?? 'auto',format.lineSpacing ?? 1].join('/');
      })).size>1;
      if (mixed || props.lineRule && props.lineRule!=='auto') {
        amount.value = '';
        amount.placeholder = mixed ? label(['混合','Mixed']) : numeric(props.lineSpacing)+' pt';
        amount.title = mixed ? amount.placeholder : label(props.lineRule==='exact'?['固定值','Exact']:['最小值','At least']) + ' ' + amount.placeholder;
      }
      amount.min = '0.1'; amount.step = '0.01'; amount.max = '100';
      bindNumber(amount,lineSpacing=>({lineSpacing,lineRule:'auto'}));
      const line = (name:Caption, glyph:string, v:number) => tools.action(name,glyph,() =>
        patch({lineSpacing:Math.min(100,Math.max(.1,Math.round(v*100)/100)),lineRule:'auto'}),
        {compact:true,disabled:!mixed && (v<spacing ? spacing<=.1 : spacing>=100)});
      const displayGrid=tools.action(['显示网格线','Show document grid'],'grid-3x3',anchor=>{
        anchor.setAttribute('aria-pressed',String(root.toggleAttribute('data-word-show-grid')));
      },{disabled:!grid,pressed:grid && root.hasAttribute('data-word-show-grid')});
      const snap=tools.action(['与网格对齐','Snap to grid'],'grid-3x3',() => patch({snapToGrid:props.snapToGrid === false}),
        {disabled:!grid,pressed:grid && props.snapToGrid !== false});
      if (!grid) for (const action of [displayGrid,snap]) {
        const reason=label(['当前节未启用文档网格，请先在页面设置中启用。','Enable the document grid for this section in Page setup.']);
        action.dataset.hint=action.title=reason;
        action.setAttribute('aria-description',reason);
      }
      const levels = Array.from({length:9},(_,i) => [String(i),[String(i+1),String(i+1)]] as const);
      return { ...tools.tab('paragraph-layout',caption,
        tools.group(['布局','Layout'],tools.primary(tools.action(['关闭段落布局','Close paragraph layout'],'x',close)),
          tools.rows([progress],[nav(-1,['上一段','Previous paragraph']),nav(1,['下一段','Next paragraph'])])),
        tools.group(['段落间距','Paragraph spacing'],tools.rows([
          line(['减小行距','Decrease spacing'],'minus',spacing-.1),amount,line(['增大行距','Increase spacing'],'plus',spacing+.1),
        ],[tools.action(['紧凑','Compact'],'chevrons-down-up',() => patch({spaceBefore:0,spaceAfter:0,lineSpacing:1,lineRule:'auto'})),
           tools.action(['宽松','Relaxed'],'chevrons-up-down',() => patch({spaceBefore:6,spaceAfter:6,lineSpacing:1.5,lineRule:'auto'}))])),
        tools.group(['缩进和段距（磅）','Indent and spacing (pt)'],tools.rows([
          distance('leftIndent'),distance('rightIndent'),distance('firstLineIndent')],
          [distance('spaceBefore'),distance('spaceAfter'),distance('hangingIndent')])),
        tools.group(['大纲与网格','Outline and grid'],tools.select(['大纲级别','Outline level'],String(block.outlineLevel ?? 9),
          [['9',['普通文本','Body text']], ...levels], level => patch({outlineLevel:Number(level)})),
          displayGrid,snap),
        tools.group(['对齐','Alignment'],...alignment.map(([a,zh,en,glyph]) =>
          tools.action([zh,en],glyph,() => patch({alignment:a}),{compact:true,pressed:props.alignment === a})))
      ), contextual:true };
    },
  };
}
