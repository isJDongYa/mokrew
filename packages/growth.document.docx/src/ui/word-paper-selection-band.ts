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
function selectionBand(page: HTMLElement) {
  const bounds = page.getBoundingClientRect();
  const text = bounds.left + (parseFloat(getComputedStyle(page).paddingLeft) || 0) * bounds.width / (page.offsetWidth || 1);
  return { start: text - 14, end: text - 3 };
}

// The paragraph grip floats above the sheet. Use the actual rendered button width,
// since the toolbar theme and the paper zoom need not share a scale.
export function reserveSelectionBand(paragraph: HTMLElement, grip: HTMLElement): void {
  const page = paragraph.closest<HTMLElement>('.office-page');
  if (!page || !grip.offsetParent) return;
  const { start, end } = selectionBand(page);
  const box = grip.getBoundingClientRect();
  if (box.right <= start - 1 || box.left > end + 1) return;
  const origin = grip.offsetParent.getBoundingClientRect().left;
  const left = Math.floor(start - origin - box.width - 2);
  if (left >= 1) { grip.style.left = left + 'px'; return }
  const after = Math.ceil(paragraph.getBoundingClientRect().right - origin + 4);
  if (after + box.width <= grip.offsetParent.clientWidth) grip.style.left = after + 'px';
  else grip.hidden = true;
}

type PaperPoint = { node: Node; offset: number };
type PaperLine = { start: PaperPoint; end: PaperPoint };

export function wordPaperSelectionBand(root: HTMLElement, signal: AbortSignal, options: {
  selectParagraph: (id: string) => void;
  selectionChanged: (paragraph: HTMLElement) => void;
  enabled: () => boolean;
}): void {
  const document = root.ownerDocument;
  const view = document.defaultView ?? window;
  const paragraphs = 'p[data-word-paper-text]:not(td p, th p, .word-page-story p, .word-text-box p, .word-page-notes p)';
  let drag: { pointer: number; x: number; anchor: PaperLine; paragraph: HTMLElement; moved: boolean; y: number } | undefined;
  let mouse: { pointer: number; paragraph: HTMLElement } | undefined;

  function target(x: number, y: number, inBand: boolean): HTMLElement | undefined {
    const hit = document.elementFromPoint(x, y);
    const page = hit?.closest<HTMLElement>('.office-page');
    if (!page || !root.contains(page) || inBand
      && hit?.closest('[data-word-table], [data-word-story], .word-table-handles, button, input')) return;
    if (inBand) {
      const { start, end } = selectionBand(page);
      if (x < start || x > end) return;
    }
    for (const paragraph of page.querySelectorAll<HTMLElement>(paragraphs)) {
      const line = paragraph.getBoundingClientRect();
      if (y >= line.top && y < line.bottom) return paragraph;
    }
    return undefined;
  }

  function lineAt(paragraph: HTMLElement, y: number): PaperLine | undefined {
    const bounds = paragraph.getBoundingClientRect();
    const caret = document.caretRangeFromPoint(bounds.left + 1, y);
    const selection = document.getSelection();
    if (!selection || !caret || !paragraph.contains(caret.startContainer)) return;
    selection.setBaseAndExtent(caret.startContainer, caret.startOffset, caret.startContainer, caret.startOffset);
    selection.modify('move', 'backward', 'lineboundary');
    const start = { node: selection.focusNode, offset: selection.focusOffset };
    selection.modify('move', 'forward', 'lineboundary');
    const end = { node: selection.focusNode, offset: selection.focusOffset };
    if (!start.node || !end.node || !paragraph.contains(start.node) || !paragraph.contains(end.node)) return;
    return { start:{node:start.node,offset:start.offset}, end:{node:end.node,offset:end.offset} };
  }

  function finish(): void {
    const current = drag;
    drag = undefined;
    delete root.dataset.wordSelectionBand;
    if (current && root.hasPointerCapture(current.pointer)) root.releasePointerCapture(current.pointer);
  }
  root.addEventListener('pointermove', event => {
    if (!drag && !event.buttons) root.toggleAttribute('data-word-selection-band', options.enabled() && Boolean(target(event.clientX, event.clientY, true)));
  }, { signal });
  root.addEventListener('pointerleave', () => { if (!drag) delete root.dataset.wordSelectionBand }, { signal });
  root.addEventListener('pointerdown', event => {
    mouse = undefined;
    if (!options.enabled() || event.button !== 0 || event.pointerType !== 'mouse') return;
    const paragraph = target(event.clientX, event.clientY, true);
    if (!paragraph) return;
    mouse = { pointer: event.pointerId, paragraph };
    event.stopImmediatePropagation();
  }, { signal, capture: true });
  root.addEventListener('mousedown', event => {
    const current = mouse;
    mouse = undefined;
    if (!current) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    const { pointer, paragraph } = current;
    if (event.detail === 2 && paragraph.dataset.paragraph) {
      options.selectParagraph(paragraph.dataset.paragraph);
      return;
    }
    root.focus({ preventScroll: true });
    const line = lineAt(paragraph, event.clientY);
    if (!line) return;
    document.getSelection()?.setBaseAndExtent(line.start.node, line.start.offset, line.end.node, line.end.offset);
    drag = { pointer, x: event.clientX, y: event.clientY, anchor: line, paragraph, moved: false };
  }, { signal, capture: true });
  view.addEventListener('pointermove', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    if (!drag.moved) {
      if (Math.hypot(event.clientY - drag.y, event.clientX - drag.x) < 4) return;
      drag.moved = true;
      root.setPointerCapture(event.pointerId);
    }
    const paragraph = target(drag.x, event.clientY, false);
    if (!paragraph) return;
    const line = lineAt(paragraph, event.clientY);
    if (!line) return;
    const forward = event.clientY >= drag.y;
    const anchor = forward ? drag.anchor.start : drag.anchor.end;
    const focus = forward ? line.end : line.start;
    document.getSelection()?.setBaseAndExtent(anchor.node, anchor.offset, focus.node, focus.offset);
    drag.paragraph = paragraph;
  }, { signal, capture: true });
  view.addEventListener('pointerup', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    const { paragraph } = drag;
    event.stopPropagation();
    finish();
    options.selectionChanged(paragraph);
  }, { signal, capture: true });
  root.addEventListener('lostpointercapture', finish, { signal });
  view.addEventListener('pointercancel', finish, { signal });
  view.addEventListener('blur', finish, { signal });
  signal.addEventListener('abort', finish, { once: true });
}
