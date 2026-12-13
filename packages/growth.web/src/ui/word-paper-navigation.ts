import { wordPaperPoint } from './word-paper-input.js';
import { wordFragmentEnd, wordFragmentStart, wordTextPoint } from './word/render/word-paragraph-flow.js';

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
  if (!byRegion && owner.closest('.word-text-box-story')) return moveInsideBox(root,owner,selection,event,byLine);
  if (vertical || byCharacter && !selection.isCollapsed && !event.shiftKey) return;
  const special = '[data-word-story], .word-page-notes, [data-word-graphic], .word-paper-control';
  if (byLine) {
    selection.modify(event.shiftKey ? 'extend' : 'move', event.key === 'End' || event.key === 'ArrowRight' ? 'forward' : 'backward', 'lineboundary');
    const destination = selection.focusNode;
    const target = (destination instanceof Element ? destination : destination?.parentElement)?.closest<HTMLElement>('[data-word-paper-text]');
    if (!target) return;
    revealCaret(root, target, destination!, selection.focusOffset);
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
  const point = wordPaperPoint(root,selection.focusNode!,selection.focusOffset);
  if (!point) return;
  if (!byLine && !event.shiftKey && !selection.isCollapsed) {
    if (forward) selection.collapseToEnd(); else selection.collapseToStart();
    event.preventDefault();
    const focus = selection.focusNode!;
    const target = (focus instanceof Element ? focus : focus.parentElement)?.closest<HTMLElement>('[data-word-paper-text]') ?? owner;
    revealCaret(root,target,focus,selection.focusOffset);
    return target;
  }
  const start = wordFragmentStart(owner);
  const end = wordFragmentEnd(owner);
  if (alongText && !byLine) {
    const offset = point.offset - start;
    const segment = new Intl.Segmenter(undefined,{granularity:'grapheme'}).segment(owner.textContent ?? '')
      .containing(forward ? offset : offset - 1);
    if (segment) return moveTo(root,selection,owner,start + segment.index + (forward ? segment.segment.length : 0),event);
  } else {
    const anchor = selection.anchorNode!, original = selection.focusNode!;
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
  const link = box.dataset.textBoxStory;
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
