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
import { wordFieldTarget } from '@mokrew/docx-shared/bookmark-fields';
import { element } from '@mokrew/workbench/ui/elements';
import { isList, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { wordPaperPoint, type WordPaperPoint } from './word-paper-input.js';
import { wordFragmentEnd, wordFragmentStart, wordTextPoint } from './word/render/word-paragraph-flow.js';

export const wordMarkKinds = [
  ['paragraph',['段落标记','Paragraph marks']], ['space',['空格','Spaces']],
  ['tab',['制表符','Tab characters']], ['soft',['手动换行符','Manual line breaks']],
  ['page',['分页符','Page breaks']], ['column',['分栏符','Column breaks']],
  ['section',['分节符','Section breaks']], ['bookmark',['书签标记','Bookmark marks']],
] as const;
type WordMarkKind = typeof wordMarkKinds[number][0];

export function wordMarkOptions(key:string, visible:()=>boolean, change:(show:boolean)=>void) {
  const all=wordMarkKinds.map(([kind])=>kind);
  let chosen=new Set(all);
  const margin={layout:true,grip:true};
  try {
    for (const name of ['layout','grip'] as const) margin[name]=localStorage.getItem(key+':'+name)!=='false';
    const saved:unknown=JSON.parse(localStorage.getItem(key)??'null');
    if (isList(saved)) {
      const valid=saved.filter((kind):kind is WordMarkKind=>all.some(mark=>mark===kind));
      if (valid.length) chosen=new Set(valid);
    }
  } catch { /* Keep all marks when the local view setting cannot be read. */ }
  return {
    marginShown:(name:keyof typeof margin)=>margin[name],
    toggleMargin:(name:keyof typeof margin)=>{
      margin[name]=!margin[name];
      localStorage.setItem(key+':'+name,String(margin[name]));
      change(visible());
    },
    includes:(kind:WordMarkKind)=>chosen.has(kind),
    toggle:(kind?:WordMarkKind)=>{
      if (!kind) chosen=new Set(all);
      else if (!visible()) chosen=new Set([kind]);
      else if (!chosen.delete(kind)) chosen.add(kind);
      const enabled=chosen.size>0;
      if (!enabled) chosen=new Set(all);
      localStorage.setItem(key,JSON.stringify([...chosen]));
      change(enabled);
    },
  };
}
export type WordMarkOptions=ReturnType<typeof wordMarkOptions>;

type BookmarkBoundary = { name: string; offset: number; opening: boolean };
export type WordBreakTarget = { sectionId: string } | { paragraphId: string; breakType: 'page' | 'column'; ordinal?: number };

export function wordBookmarkMarks(word: Fields) {
  const bookmarks = records(word.bookmarks);
  const boundaries = new Map<string, BookmarkBoundary[]>();
  for (const bookmark of bookmarks) {
    const name = stringValue(bookmark.name);
    if (!name || name.startsWith('_')) continue;
    for (const edge of ['start', 'end'] as const) {
      const paragraph = stringValue(bookmark[edge + 'ParagraphId']);
      const offset = bookmark[edge + 'Offset'];
      if (!paragraph || typeof offset !== 'number') continue;
      const markers = boundaries.get(paragraph) ?? [];
      markers.push({ name, offset, opening: edge === 'start' });
      boundaries.set(paragraph, markers);
    }
  }
  return { boundaries, missing:wordMissingReferences(word) };
}

export function wordMissingReferences(word: Fields) {
  const names = new Set(records(word.bookmarks).map(bookmark => stringValue(bookmark.name).toLowerCase()));
  const fields = records(word.fields).flatMap(field => {
    const target = wordFieldTarget(field.instruction);
    return target && typeof field.id === 'string' && (target.variable || ['REF','PAGEREF','NOTEREF'].includes(target.command))
      ? [{ id: field.id, ...target }] : [];
  });
  const variables = new Set(fields.filter(field => field.variable).map(field => field.name.toLowerCase()));
  const missing = new Map(fields.filter(field => !field.variable && !names.has(field.name.toLowerCase())
    && (field.command !== 'REF' || !variables.has(field.name.toLowerCase()))).map(field => [field.id, field.name]));
  const bibliography=object(word.bibliography);
  const tags=new Set(records(bibliography.sources).map(source=>source.tag));
  for (const field of records(word.fields)) {
    if (field.locked || !isList(field.bibliographyTags)) continue;
    const absent=field.bibliographyTags.filter(tag=>!tags.has(tag));
    if (absent.length) missing.set(stringValue(field.id),absent.join(', '));
  }
  return missing;
}

export function mountWordFormattingMarks(root: HTMLElement, signal: AbortSignal, options: {
  enabled: () => boolean;
  filter?: WordMarkOptions;
  label: (caption: Caption) => string;
  select: (point: WordPaperPoint) => void;
  removeBreak?: (target: WordBreakTarget, button: HTMLElement) => void;
  bookmarks: ReturnType<typeof wordBookmarkMarks>;
}) {
  const layer = element('div', 'word-format-marks');
  layer.contentEditable = 'false';
  const document = root.ownerDocument;
  const view = document.defaultView ?? window;
  type MarkPoint = { node: Node; offset: number };
  const targets = new WeakMap<Element, MarkPoint>();
  const breaks = new WeakMap<HTMLElement, WordBreakTarget>();
  let selectedBreak = '';
  const markSelection = () => {
    for (const marker of layer.querySelectorAll<HTMLElement>('[data-word-format-break]')) {
      marker.setAttribute('aria-pressed', String(marker.dataset.wordFormatBreak === selectedBreak));
    }
  };
  document.addEventListener('pointerdown', event => {
    if (!selectedBreak || event.target instanceof Node && layer.contains(event.target)) return;
    selectedBreak = '';
    markSelection();
  }, { capture: true, signal });
  layer.addEventListener('click', event => {
    const marker = event.target instanceof HTMLElement && event.target.closest<HTMLElement>('[data-word-format-break]');
    if (!marker) return;
    event.stopPropagation();
    selectedBreak = marker.dataset.wordFormatBreak ?? '';
    markSelection();
  }, { signal });
  layer.addEventListener('keydown', event => {
    const marker = event.target instanceof HTMLElement && event.target.closest<HTMLElement>('[data-word-format-break]');
    if (event.isComposing || !marker || !['Backspace', 'Delete', 'Escape'].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    if (event.key === 'Escape') {
      selectedBreak = '';
      markSelection();
      root.focus({ preventScroll: true });
    } else {
      const target = breaks.get(marker);
      if (target) options.removeBreak?.(target, marker);
    }
  }, { signal });
  layer.addEventListener('pointerdown', event => {
    const address = event.target instanceof Element && targets.get(event.target);
    if (event.button !== 0 || !address) return;
    let offset = address.offset;
    if (event.target instanceof HTMLElement && event.target.dataset.wordFormatMark === 'space'
        && address.node instanceof Text && address.node.data[offset] === ' ') {
      // The dot can be wider than the space and cover the following caret.
      // Compare actual text edges so RTL spaces use their own writing direction.
      const edge = document.createRange();
      edge.setStart(address.node,offset);
      edge.collapse(true);
      const start = edge.getBoundingClientRect();
      edge.setStart(address.node,offset + 1);
      edge.collapse(true);
      const end = edge.getBoundingClientRect();
      const distance = (box:DOMRect) => Math.hypot(event.clientX-box.left,event.clientY-box.top-box.height/2);
      if (end.height && distance(end) + 1 < distance(start)) offset++;
    }
    const point = wordPaperPoint(root, address.node, offset);
    if (!point) return;
    event.preventDefault();
    event.stopPropagation();
    options.select(point);
  }, { signal });
  let frame = 0;
  function paint(): void {
    frame = 0;
    const marksEnabled = options.enabled();
    const includes = (kind:WordMarkKind)=>options.filter?.includes(kind)??true;
    if (!marksEnabled) selectedBreak = '';
    if (!marksEnabled && !options.bookmarks.missing.size) { layer.remove(); return }
    const viewport = root.getBoundingClientRect();
    const inset = [viewport.top, view.innerWidth - viewport.right, view.innerHeight - viewport.bottom, viewport.left];
    layer.style.clipPath = 'inset(' + inset.map(edge => Math.max(0, edge) + 'px').join(' ') + ')';
    const output = document.createDocumentFragment();
    const range = document.createRange();
    const place = (kind: string, symbol: string, box: DOMRect, point?: MarkPoint, target?: WordBreakTarget) => {
      const before = kind === 'page' || kind === 'column' || kind === 'section';
      if (box.bottom < viewport.top || box.top > viewport.bottom || box.left > viewport.right || box.right < viewport.left) return;
      const mark = target ? element('button', 'word-format-mark', symbol) : element('span', 'word-format-mark', symbol);
      if (target) {
        if (mark instanceof HTMLButtonElement) mark.type = 'button';
        const key = 'sectionId' in target ? target.sectionId : target.paragraphId + ':' + (target.ordinal ?? 'paragraph');
        mark.dataset.wordFormatBreak = key;
        mark.setAttribute('aria-pressed', String(key === selectedBreak));
        mark.setAttribute('aria-label', symbol);
        if (options.removeBreak) mark.setAttribute('aria-keyshortcuts', 'Delete Backspace');
        breaks.set(mark, target);
      } else mark.setAttribute('aria-hidden', 'true');
      mark.dataset.wordFormatMark = kind;
      mark.style.left = (before ? box.left : box.left + box.width / 2) + 'px';
      mark.style.top = (before ? box.top - 12 : box.top + box.height / 2) + 'px';
      if (before) mark.style.width = box.width + 'px';
      if (point) {
        mark.dataset.wordFormatTarget = '';
        targets.set(mark, point);
      }
      output.append(mark);
      return mark;
    };
    const shown = '.office-page:not([hidden])';
    for (const page of root.querySelectorAll<HTMLElement>(shown)) {
      const pageBounds = page.getBoundingClientRect();
      if (pageBounds.bottom < viewport.top || pageBounds.top > viewport.bottom) continue;
      if (options.bookmarks.missing.size) for (const field of page.querySelectorAll<HTMLElement>('[data-word-field-id]:not([hidden])')) {
        const name = options.bookmarks.missing.get(field.dataset.wordFieldId ?? '');
        if (!name) continue;
        const bounds = field.getBoundingClientRect();
        if (!bounds.height && !bounds.width) continue;
        const icon = place('missing-reference', '!', new DOMRect(bounds.right, bounds.top, 0, bounds.height));
        if (!icon) continue;
        icon.title = options.label(['交叉引用找不到书签 ', 'Cross-reference cannot find bookmark ']) + name;
        icon.dataset.hint = icon.title;
        icon.setAttribute('aria-label', icon.title);
        icon.setAttribute('role', 'img');
        icon.removeAttribute('aria-hidden');
        icon.dataset.wordReferenceField = field.dataset.wordFieldId;
      }
      if (!marksEnabled) continue;
      for (const node of page.querySelectorAll<HTMLElement>('[data-word-hard-break-before], [data-word-section-break-before]')) {
        const bounds = node.getBoundingClientRect();
        const kind = node.dataset.wordHardBreakBefore;
        const paragraphId = node.dataset.wordHardBreakParagraph;
        if ((kind === 'page' || kind === 'column') && includes(kind)) {
          const ordinal = node.dataset.wordHardBreakOrdinal;
          place(kind, options.label(kind === 'column' ? ['分栏符', 'Column break'] : ['分页符', 'Page break']), bounds, undefined,
            paragraphId ? { paragraphId, breakType: kind, ...(ordinal !== undefined ? { ordinal: Number(ordinal) } : {}) } : undefined);
        }
        const sectionId = node.dataset.wordSectionBreakBefore;
        if (sectionId !== undefined && includes('section')) {
          const box = kind ? new DOMRect(bounds.x, bounds.y - 13, bounds.width, bounds.height) : bounds;
          const start=node.dataset.wordSectionStart;
          const title=options.label(start==='continuous'?['分节符（连续）','Section break (continuous)']:
            start==='oddPage'?['分节符（奇数页）','Section break (odd page)']:
            start==='evenPage'?['分节符（偶数页）','Section break (even page)']:
            ['分节符（下一页）','Section break (next page)']);
          place('section', title, box, undefined, sectionId ? { sectionId } : undefined);
        }
      }
      for (const paragraph of page.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
        const bounds = paragraph.getBoundingClientRect();
        if (!bounds.height || bounds.bottom < viewport.top || bounds.top > viewport.bottom) continue;
        const start = wordFragmentStart(paragraph);
        const finish = wordFragmentEnd(paragraph);
        if (includes('bookmark') && !paragraph.closest('[data-word-repeated-header]')) for (const mark of options.bookmarks.boundaries.get(paragraph.dataset.paragraph ?? '') ?? []) {
          if (mark.offset < start || mark.offset > finish
            || (mark.opening ? mark.offset === finish && paragraph.hasAttribute('data-word-continues')
              : mark.offset === start && start > 0)) continue;
          const point = wordTextPoint(paragraph, mark.offset);
          range.setStart(point.node, point.offset);
          range.collapse(true);
          const box = range.getBoundingClientRect();
          if (!box.height) continue;
          const bracket = place(mark.opening ? 'bookmark-start' : 'bookmark-end', mark.opening ? '[' : ']', box, point);
          if (bracket) {
            bracket.dataset.wordBookmarkMark = mark.name;
            bracket.title = options.label(['书签 ', 'Bookmark ']) + mark.name;
          }
        }
        if (includes('space')) {
          const texts = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
          for (let node = texts.nextNode(); node; node = texts.nextNode()) {
            if(!(node instanceof Text))continue;
            if (node.parentElement?.closest('[hidden],[data-word-inline-length], [contenteditable=false], .word-list-marker')) continue;
            for (const space of node.data.matchAll(/[ \u00a0]/gu)) {
              range.setStart(node, space.index);
              range.setEnd(node, space.index + 1);
              const rect = range.getBoundingClientRect();
              if (rect.height) place('space', '·', rect, { node, offset: space.index });
            }
          }
        }
        if (includes('tab')) for (const tab of paragraph.querySelectorAll<HTMLElement>('[data-word-tab]')) {
          place('tab', '→', tab.getBoundingClientRect(), { node: tab, offset: 0 });
        }
        if (includes('soft')) for (const soft of paragraph.querySelectorAll<HTMLElement>('[data-word-soft-break]')) {
          const rect = [...soft.getClientRects()].find(box => box.height);
          if (rect) place('soft', '↵', rect, { node: soft, offset: 0 });
        }
        if (includes('paragraph') && !paragraph.hasAttribute('data-word-continues')) {
          const end = wordTextPoint(paragraph, wordFragmentEnd(paragraph));
          range.setStart(end.node, end.offset);
          range.collapse(true);
          const rect = range.getBoundingClientRect();
          place('paragraph', '¶', rect.height ? rect : new DOMRect(bounds.left, bounds.top, 1, bounds.height),
            end);
        }
      }
    }
    const focusedBreak = document.activeElement instanceof HTMLElement ? document.activeElement.dataset.wordFormatBreak : undefined;
    layer.replaceChildren(output);
    if (!layer.isConnected) root.append(layer);
    if (focusedBreak) layer.querySelector<HTMLElement>('[data-word-format-break="' + CSS.escape(focusedBreak) + '"]')?.focus({ preventScroll: true });
  }
  function schedule(): void {
    if (frame) return;
    if (options.enabled() || options.bookmarks.missing.size || layer.isConnected) frame = view.requestAnimationFrame(paint);
  }
  const resize = new ResizeObserver(schedule);
  resize.observe(root);
  root.addEventListener('scroll', schedule, { signal });
  document.fonts.addEventListener('loadingdone', schedule, { signal });
  signal.addEventListener('abort', () => {
    view.cancelAnimationFrame(frame);
    resize.disconnect();
    layer.remove();
  }, { once: true });
  schedule();
  return schedule;
}
