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
import { wordPaperPoint } from './word-paper-input.js';
import { wordFragmentEnd, wordFragmentStart, wordTextPoint } from './word/render/word-paragraph-flow.js';

// A page does not reflow just because its viewport shrank. Blink can leave a
// focused insertion point behind the status bar after a window or Dock resize.
export function trackWordCaretOnResize(root: HTMLElement, signal: AbortSignal): void {
  let width = 0, height = 0;
  const observer = new ResizeObserver(() => {
    const previousWidth = width, previousHeight = height;
    width = root.clientWidth;
    height = root.clientHeight;
    if (signal.aborted || !width || !height || !previousWidth || !previousHeight ||
        width >= previousWidth && height >= previousHeight || root.ownerDocument.activeElement !== root) return;
    const selection = root.ownerDocument.getSelection();
    if (!selection?.isCollapsed || !selection.rangeCount || !selection.focusNode || !root.contains(selection.focusNode)) return;
    const rect = selection.getRangeAt(0).getClientRects()[0];
    if (!rect?.height) return;
    const bounds = root.getBoundingClientRect();
    const x = rect.left - bounds.left, y = (rect.top + rect.bottom) / 2 - bounds.top;
    // An editor may deliberately scroll away from its caret to read. Keep
    // that view, and never collapse or scroll a range selected across pages.
    if (x < 0 || x >= previousWidth || y < 0 || y >= previousHeight) return;
    const top = Math.max(0, rect.bottom - bounds.top - height + 12);
    const left = Math.max(0, rect.right - bounds.left - width + 12);
    if (top || left) root.scrollBy({ top, left });
  });
  observer.observe(root);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
}

export function moveWordPaperBoundary(root: HTMLElement, event: KeyboardEvent): HTMLElement | undefined {
  const mac = navigator.platform.startsWith('Mac');
  const startEnd = event.key === 'Home' || event.key === 'End';
  const horizontal = event.key === 'ArrowLeft' || event.key === 'ArrowRight';
  const byLine = !event.altKey && (startEnd && !event.ctrlKey && !event.metaKey || mac && event.metaKey && !event.ctrlKey && horizontal);
  const byRegion = !event.altKey && (mac && event.metaKey && !event.ctrlKey && ['ArrowUp', 'ArrowDown'].includes(event.key)
    || !mac && event.ctrlKey && !event.metaKey && startEnd);
  const byCharacter = horizontal && !event.altKey && !event.ctrlKey && !event.metaKey;
  const vertical = ['ArrowUp','ArrowDown'].includes(event.key) && !event.altKey && !event.ctrlKey && !event.metaKey;
  if (!byLine && !byRegion && !byCharacter && !vertical) return;
  const document = root.ownerDocument;
  const selection = document.getSelection();
  const focus = selection?.focusNode;
  const element = focus instanceof Element ? focus : focus?.parentElement;
  const owner = element?.closest<HTMLElement>('[data-word-paper-text]');
  if (!owner || !focus || !selection || !root.contains(owner)) return;
  if (vertical && owner.matches('.word-paper-control[data-word-text-control][aria-multiline="true"]')) {
    const moved = moveControlLine(root, owner, selection, event);
    if (moved) return moved;
  }
  if (!byRegion && owner.closest('.word-text-box-story')) return moveInsideBox(root,owner,selection,event,byLine);
  if (vertical || byCharacter && !selection.isCollapsed && !event.shiftKey) return;
  const special = '[data-word-story], .word-page-notes, [data-word-graphic], .word-paper-control';
  if (byLine) {
    selection.modify(event.shiftKey ? 'extend' : 'move', event.key === 'End' || event.key === 'ArrowRight' ? 'forward' : 'backward', 'lineboundary');
    const destination = selection.focusNode;
    const target = (destination instanceof Element ? destination : destination?.parentElement)?.closest<HTMLElement>('[data-word-paper-text]');
    if (!target) return;
    revealCaret(root, target, destination, selection.focusOffset);
    event.preventDefault();
    return target;
  }
  const selectable = '[data-word-paper-text]:not([data-word-story] *, .word-page-notes *, [data-word-graphic] *, .word-paper-control *, [data-word-repeated-header] *)';
  if (byRegion) {
    const scope = owner.closest(special + ', [data-word-cell]');
    const candidates = scope
      ? [scope, ...scope.querySelectorAll<HTMLElement>('[data-word-paper-text]')].filter((node): node is HTMLElement => node instanceof HTMLElement && node.hasAttribute('data-word-paper-text'))
      : [...root.querySelectorAll<HTMLElement>(selectable)].filter(node => !node.closest('.office-page[hidden]'));
    const ending = event.key === 'End' || event.key === 'ArrowDown';
    const target = ending ? candidates.at(-1) : candidates[0];
    if (target) return moveTo(root, selection, target, ending ? wordFragmentEnd(target) : wordFragmentStart(target), event);
    return;
  }
  const page = owner.closest('.office-page');
  if (!page || owner.closest(special)) return;
  const style = getComputedStyle(owner);
  if (style.writingMode !== 'horizontal-tb') return;
  const forward = (event.key === 'ArrowRight') !== (style.direction === 'rtl');
  const point = wordPaperPoint(root, focus, selection.focusOffset);
  const text = owner.textContent ?? '';
  if (point && hasRtlText(text)) {
    const moved=moveVisualCaret(root,owner,selection,event,point.offset,forward,text);
    if(moved)return moved;
  } else if (point && /[\p{M}\p{Emoji_Modifier}\p{Regional_Indicator}\u200d]/u.test(text) &&
      !owner.querySelector('br,[data-word-inline-length],ruby,[hidden]')) {
    // Chromium can stop at a formatting edge inside a grapheme. Keep native
    // navigation for single units and for the edges of a page fragment.
    const start = wordFragmentStart(owner);
    const segment = clusters.segment(text).containing(point.offset - start - (forward ? 0 : 1));
    if (segment && segment.segment.length > 1) {
      return moveTo(root,selection,owner,start + segment.index + (forward ? segment.segment.length : 0),event);
    }
  }
  const boundary = forward ? wordFragmentEnd(owner) : wordFragmentStart(owner);
  if (!point || point.offset !== boundary) return;
  const cellId = owner.closest<HTMLElement>('[data-word-cell]')?.dataset.wordCell;
  const candidates = [...root.querySelectorAll<HTMLElement>(selectable)].filter(node => {
    const paper = node.closest('.office-page');
    return paper && !paper.hasAttribute('hidden') && (!cellId || node.closest<HTMLElement>('[data-word-cell]')?.dataset.wordCell === cellId);
  });
  const index = candidates.indexOf(owner);
  const target = index >= 0 ? candidates[index + (forward ? 1 : -1)] : undefined;
  if (!target || target.closest('.office-page') === page && target.closest('.word-column') === owner.closest('.word-column')) return;
  return moveTo(root, selection, target, forward ? wordFragmentStart(target) : wordFragmentEnd(target), event);
}

const clusters=new Intl.Segmenter(undefined,{granularity:'grapheme'});

function hasRtlText(text:string) {
  return /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}]/u.test(text);
}

function moveVisualCaret(root:HTMLElement,owner:HTMLElement,selection:Selection,event:KeyboardEvent,
  offset:number,forward:boolean,text:string) {
  const next=visualWordCaret(owner,selection,offset,event.key==='ArrowRight',forward,text);
  if (next) {
    if(event.shiftKey && selection.anchorNode) selection.setBaseAndExtent(selection.anchorNode, selection.anchorOffset, next.node, next.offset);
    else selection.collapse(next.node,next.offset);
    revealCaret(root,owner,next.node,next.offset);
    event.preventDefault();
    return owner;
  }
  return undefined;
}

// In a mixed line Chromium's "right" selection command can advance the
// logical offset while the caret moves left. Compare shaped caret rectangles
// on the current line, keeping both DOM edges at opposite-direction runs.
function visualWordCaret(owner:HTMLElement,selection:Selection,current:number,right:boolean,forward:boolean,text:string) {
  if (!selection.focusNode || owner.querySelector('br,[data-word-inline-length],ruby,[hidden]')) return;
  const range=owner.ownerDocument.createRange();
  range.setStart(selection.focusNode,selection.focusOffset);
  range.collapse(true);
  const here=range.getClientRects()[0];
  if(!here?.height)return;
  const middle=here.y+here.height/2;
  const onLine=(lineY:number,origin:number)=>{
    const walker=owner.ownerDocument.createTreeWalker(owner,NodeFilter.SHOW_TEXT);
    const start=wordFragmentStart(owner);
    let base=start;
    // Segment the whole fragment once. A run boundary may have two caret
    // rectangles, but neither is a legal stop inside a single grapheme.
    const boundaries=clusters.segment(text)[Symbol.iterator]();
    let boundary=boundaries.next();
    let best:{node:Text;offset:number;distance:number;steps:number}|undefined;
    for(let node=walker.nextNode();node;node=walker.nextNode()) {
      if(!(node instanceof Text))continue;
      range.selectNodeContents(node);
      const bounds=range.getBoundingClientRect();
      if (bounds.bottom>=lineY && bounds.top<=lineY) {
        const consider=(offset:number)=>{
          const steps=Math.abs(base+offset-current);
          if (!steps) return;
          range.setStart(node,offset);
          range.collapse(true);
          const other=range.getClientRects()[0];
          if(!other || other.top>lineY || other.bottom<lineY)return;
          const distance=right ? other.x-origin : origin-other.x;
          if (distance<=.25 || best && (distance>best.distance+.25 ||
              Math.abs(distance-best.distance)<=.25 && steps>=best.steps))return;
          best={node,offset,distance,steps};
        };
        const from=base-start, end=from+node.length;
        while (!boundary.done && boundary.value.index<end) {
          if (boundary.value.index>=from) consider(boundary.value.index-from);
          boundary=boundaries.next();
        }
        if (end===text.length || !boundary.done && boundary.value.index===end) consider(node.length);
      }
      base+=node.length;
    }
    return best;
  };
  const next=onLine(middle,here.x);
  if (next) return next;
  // At a visual line edge, Blink can move back into the same directional
  // run. Find the other edge of the adjacent line in reading order.
  range.selectNodeContents(owner);
  let adjacent:DOMRect|undefined;
  for (const rect of range.getClientRects()) {
    if (!rect.height || (forward ? rect.top<=middle : rect.bottom>=middle)) continue;
    if (!adjacent || (forward ? rect.top<adjacent.top : rect.bottom>adjacent.bottom)) adjacent=rect;
  }
  if (adjacent) {
    const bounds=range.getBoundingClientRect();
    return onLine(adjacent.y+adjacent.height/2,right ? bounds.left-1 : bounds.right+1);
  }
  return undefined;
}

// The first line of an inline control starts after its label. Subsequent
// lines start at the paragraph margin, so keeping a viewport x coordinate
// can send ArrowUp into the label. Measure from the control's own line edge.
function moveControlLine(root: HTMLElement, owner: HTMLElement, selection: Selection, event: KeyboardEvent) {
  if (!selection.isCollapsed && !event.shiftKey || !selection.focusNode) return;
  const doc = owner.ownerDocument;
  const range = doc.createRange();
  range.setStart(selection.focusNode, selection.focusOffset);
  range.collapse(true);
  const caret = range.getBoundingClientRect();
  if (!caret.height) return;
  range.selectNodeContents(owner);
  const rects = [...range.getClientRects()].filter(r => r.height > 0);
  const down = event.key === 'ArrowDown';
  const here = caret.top + caret.height / 2;
  const adjacent = rects.filter(r => down ? r.top > here : r.bottom < here)
    .sort((a,b) => down ? a.top - b.top : b.bottom - a.bottom)[0];
  if (!adjacent) return;
  const line = (y: number) => rects.filter(r => r.top <= y && r.bottom >= y);
  const y = adjacent.top + adjacent.height / 2;
  const next = line(y);
  const rtl = getComputedStyle(owner).direction === 'rtl';
  const edge = (row: DOMRect[]) => rtl ? Math.max(...row.map(r => r.right)) : Math.min(...row.map(r => r.left));
  const x = edge(next) + caret.x - edge(line(here));
  // Hit a glyph just inside the line, including when the previous line is wider.
  const left = Math.min(...next.map(r => r.left));
  const right = Math.max(...next.map(r => r.right));
  const hit = doc.caretRangeFromPoint(Math.min(right - 0.25, Math.max(left + 0.25, x)), y);
  if (!hit || !owner.contains(hit.startContainer)) return;
  if (event.shiftKey && selection.anchorNode) {
    selection.setBaseAndExtent(selection.anchorNode, selection.anchorOffset, hit.startContainer, hit.startOffset);
  } else selection.collapse(hit.startContainer, hit.startOffset);
  revealCaret(root, owner, hit.startContainer, hit.startOffset);
  event.preventDefault();
  return owner;
}

// Chromium can treat an inline text box as one object and jump to the body on ArrowRight.
function moveInsideBox(root: HTMLElement, owner: HTMLElement, selection: Selection, event: KeyboardEvent, byLine: boolean) {
  const style = getComputedStyle(owner);
  const vertical = style.writingMode.startsWith('vertical');
  const horizontal = event.key === 'ArrowRight' || event.key === 'ArrowLeft';
  const alongText = horizontal !== vertical;
  const reversed = owner.closest<HTMLElement>('.word-text-box-story')?.dataset.wordTextDirection === 'vert270';
  const increasing = horizontal ? (event.key === 'ArrowRight') !== (vertical ? style.writingMode === 'vertical-rl' : style.direction === 'rtl')
    : event.key === 'ArrowDown';
  const forward = byLine ? event.key === 'End' || event.key === 'ArrowRight' : increasing !== reversed;
  if (!selection.focusNode) return;
  const point = wordPaperPoint(root,selection.focusNode,selection.focusOffset);
  if (!point) return;
  if (!byLine && !event.shiftKey && !selection.isCollapsed) {
    if (forward) selection.collapseToEnd(); else selection.collapseToStart();
    event.preventDefault();
    const focus = selection.focusNode;
    if (!focus) return;
    const target = (focus instanceof Element ? focus : focus.parentElement)?.closest<HTMLElement>('[data-word-paper-text]') ?? owner;
    revealCaret(root,target,focus,selection.focusOffset);
    return target;
  }
  const start = wordFragmentStart(owner);
  const end = wordFragmentEnd(owner);
  if (alongText && !byLine) {
    const text=owner.textContent??'';
    if(horizontal && (style.direction==='rtl'||hasRtlText(text))){
      const moved=moveVisualCaret(root,owner,selection,event,point.offset,forward,text);
      if(moved)return moved;
    }
    const offset = point.offset - start;
    const segment = clusters.segment(owner.textContent ?? '')
      .containing(forward ? offset : offset - 1);
    if (segment) return moveTo(root,selection,owner,start + segment.index + (forward ? segment.segment.length : 0),event);
  } else {
    const anchor = selection.anchorNode, original = selection.focusNode;
    if (!anchor || !original) return;
    const from = selection.anchorOffset, to = selection.focusOffset;
    selection.modify(event.shiftKey ? 'extend' : 'move',forward ? 'forward' : 'backward',byLine ? 'lineboundary' : 'line');
    const focus = selection.focusNode;
    const next = (focus instanceof Element ? focus : focus?.parentElement)?.closest<HTMLElement>('[data-word-paper-text]');
    if (focus && next && owner.closest('.word-text-box-story')?.contains(next)) {
      event.preventDefault();
      revealCaret(root,next,focus,selection.focusOffset);
      return next;
    }
    selection.setBaseAndExtent(anchor,from,original,to);
    if (byLine) return moveTo(root,selection,owner,forward ? end : start,event);
  }
  const box = owner.closest<HTMLElement>('[data-word-text-box]');
  if (!box) return;
  const link = box.dataset.wordLinkIssue ? undefined : box.dataset.textBoxStory;
  const frames = link === undefined ? [box] : [...root.querySelectorAll<HTMLElement>('[data-text-box-story="'+CSS.escape(link)+'"]')]
    .sort((a,b)=>Number(a.dataset.textBoxSequence)-Number(b.dataset.textBoxSequence));
  const rows = frames.flatMap(frame=>[...frame.querySelectorAll<HTMLElement>('[data-word-paper-text]')]);
  const next = rows[rows.indexOf(owner) + (forward ? 1 : -1)];
  if (next) return moveTo(root,selection,next,forward ? wordFragmentStart(next) : wordFragmentEnd(next),event);
  return moveTo(root,selection,owner,forward ? end : start,event);
}

function moveTo(root: HTMLElement, selection: Selection, target: HTMLElement, offset: number, event: KeyboardEvent): HTMLElement {
  const next = wordTextPoint(target, offset);
  if (event.shiftKey && selection.anchorNode) selection.setBaseAndExtent(selection.anchorNode, selection.anchorOffset, next.node, next.offset);
  else selection.collapse(next.node, next.offset);
  revealCaret(root, target, next.node, next.offset);
  event.preventDefault();
  return target;
}

function revealCaret(root: HTMLElement, target: HTMLElement, node: Node, offset: number): void {
  const caret = root.ownerDocument.createRange();
  caret.setStart(node, offset);
  caret.collapse(true);
  const bounds = caret.getClientRects()[0] ?? target.getBoundingClientRect();
  const viewport = root.getBoundingClientRect();
  const margin = 12;
  root.scrollBy({ top: Math.min(0, bounds.top - viewport.top - margin) + Math.max(0, bounds.bottom - viewport.bottom + margin),
    left: Math.min(0, bounds.left - viewport.left - margin) + Math.max(0, bounds.right - viewport.right + margin) });
}
