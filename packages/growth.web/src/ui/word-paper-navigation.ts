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
  if (!byLine && !byRegion && !byCharacter) return;
  const document = root.ownerDocument;
  const selection = document.getSelection();
  const focus = selection?.focusNode;
  const element = focus instanceof Element ? focus : focus?.parentElement;
  const owner = element?.closest<HTMLElement>('[data-word-paper-text]');
  if (!owner || !focus || !selection || !root.contains(owner) || byCharacter && !selection.isCollapsed && !event.shiftKey) return;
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
