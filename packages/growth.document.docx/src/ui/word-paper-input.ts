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
import { optionalField } from '@mokrew/contracts/field-values';
import { wordFragmentEnd, wordFragmentStart, wordInlinePictureBoundary, wordSourceOffset, type WordInlinePictureBoundary } from './word/render/word-paragraph-flow.js';

export type WordPaperPoint = { paragraphId: string; offset: number; inlinePicture?: WordInlinePictureBoundary; fragmentEnd?: boolean; repeatedOnPage?: number };
export type WordPaperRange = { start: WordPaperPoint; end: WordPaperPoint; backward?: boolean };
export type WordHistorySelection = WordPaperRange & { additive?:boolean; collected?: (WordPaperRange & {active:boolean})[] };
export type WordPaperInput = { type: string; text: string; composed?: boolean; range: WordPaperRange; targetRange?: WordPaperRange };

export function wordPaperPoint(root: HTMLElement, node: Node, offset: number): WordPaperPoint | undefined {
  const paragraph = (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('[data-word-paper-text]');
  if (!paragraph?.dataset.paragraph || !root.contains(paragraph)) return;
  const at = wordSourceOffset(paragraph, { node, offset });
  const inlinePicture = wordInlinePictureBoundary(paragraph, { node, offset }, at);
  const fragmentEnd = paragraph.hasAttribute('data-word-continues') && at === wordFragmentEnd(paragraph) ? true
    : paragraph.hasAttribute('data-word-fragment-start') && at === wordFragmentStart(paragraph) ? false : undefined;
  const repeatedOnPage = paragraph.closest('[data-word-repeated-header]')
    ? Number(paragraph.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) || undefined : undefined;
  return { paragraphId: paragraph.dataset.paragraph, offset: at, ...optionalField('inlinePicture', inlinePicture), ...optionalField('fragmentEnd', fragmentEnd), ...optionalField('repeatedOnPage', repeatedOnPage) };
}

function paperRange(root: HTMLElement, range: AbstractRange, backward?: boolean): WordPaperRange | undefined {
  const start = wordPaperPoint(root, range.startContainer, range.startOffset);
  const end = wordPaperPoint(root, range.endContainer, range.endOffset);
  if (start && end) return { start, end, ...optionalField('backward', backward) };
  return undefined;
}

export function wordPaperSelection(root: HTMLElement): WordPaperRange | undefined {
  const selection = root.ownerDocument.getSelection();
  if (selection?.rangeCount) {
    const range = selection.getRangeAt(0);
    const backward = selection.anchorNode !== range.startContainer || selection.anchorOffset !== range.startOffset;
    return paperRange(root, range, backward);
  }
  return undefined;
}

export function bindWordPaperInput(root: HTMLElement, signal: AbortSignal, options: {
  input: (input: WordPaperInput) => void;
  restore: (range: WordPaperRange) => void;
  history: (direction: 'undo' | 'redo') => void;
}) {
  let composition: { range?: WordPaperRange; anchor?: { node: Node; offset: number }; focus?: { node: Node; offset: number };
    observer: MutationObserver; changes: MutationRecord[]; marked?: string; handoff?: string; explicitReturn?: boolean } | undefined;
  let settleComposition = 0;
  let markedHighlight: Highlight | undefined;
  const clearMarked = () => {
    if (markedHighlight && CSS.highlights?.get('word-ime-marked') === markedHighlight)
      CSS.highlights.delete('word-ime-marked');
    markedHighlight = undefined;
  };
  const editing = (event: Event) => {
    if (!(event.target instanceof HTMLElement) || !event.target.isContentEditable || event.target.closest('input,textarea,select')) return false;
    const host = event.target.closest('[contenteditable]');
    return host === root || Boolean(host?.matches('[data-word-paper-text]') && root.contains(host));
  };

  // AppKit may finish marked text just before Blink dispatches pointerdown.
  // Decide whether the spelling was echoed only after that pointer event.
  const phoneticPreedit = () => {
    const marked = composition?.marked;
    return marked && !composition?.explicitReturn && /^Mac/u.test(navigator.platform)
      && /^[a-zü]+(?:[ '’][a-zü]*)*$/iu.test(marked) ? marked : undefined;
  };
  const prepareHandoff = () => {
    if (composition) {
      const handoff = phoneticPreedit();
      if (handoff !== undefined) composition.handoff = handoff;
      else delete composition.handoff;
    }
    return composition?.range;
  };

  function restoreComposition() {
    clearMarked();
    window.clearTimeout(settleComposition);
    settleComposition = 0;
    const active = composition;
    composition = undefined;
    if (!active) return;
    active.changes.push(...active.observer.takeRecords());
    active.observer.disconnect();
    // The platform draws its marked text directly in the paper. Revert those temporary
    // mutations before committing, keeping the original nodes and their event listeners.
    for (const change of active.changes.reverse()) {
      if (change.type === 'characterData') {
        const node = change.target;
        if (node instanceof CharacterData && node.data !== change.oldValue) node.data = change.oldValue ?? '';
      } else {
        for (const node of change.addedNodes) if (node.parentNode === change.target) change.target.removeChild(node);
        const next = change.nextSibling?.parentNode === change.target ? change.nextSibling : null;
        for (const node of change.removedNodes) change.target.insertBefore(node, next);
      }
    }
    const owner = root.ownerDocument.activeElement;
    if (active.range && root.isConnected && (!owner || owner === root.ownerDocument.body || root.contains(owner))) {
      const { anchor, focus } = active;
      if (anchor && focus && root.contains(anchor.node) && root.contains(focus.node)) {
        root.ownerDocument.getSelection()?.setBaseAndExtent(anchor.node, anchor.offset, focus.node, focus.offset);
      } else options.restore(active.range);
    }
    return active.range;
  }

  root.addEventListener('compositionstart', event => {
    if (!editing(event) || composition) return;
    const range = wordPaperSelection(root);
    const selection = root.ownerDocument.getSelection();
    const anchor = selection?.anchorNode ? { node: selection.anchorNode, offset: selection.anchorOffset } : undefined;
    const focus = selection?.focusNode ? { node: selection.focusNode, offset: selection.focusOffset } : undefined;
    const changes: MutationRecord[] = [];
    const observer = new MutationObserver(records => changes.push(...records));
    observer.observe(root, { subtree: true, childList: true, characterData: true, characterDataOldValue: true });
    composition = { ...optionalField('range', range), ...optionalField('anchor', anchor), ...optionalField('focus', focus), observer, changes };
  }, { signal });
  root.addEventListener('compositionupdate', event => {
    if (composition && event.isTrusted) composition.marked = event.data;
  }, { signal });
  root.addEventListener('keydown', event => {
    if (composition && event.isTrusted) composition.explicitReturn = event.key === 'Enter';
  }, { capture: true, signal });
  // Decorate only the text already placed by the IME. Never wrap, rewrite or
  // move a native composing node. Complex split ranges retain platform paint.
  root.addEventListener('input', () => {
    if (!composition || !CSS.highlights) return;
    clearMarked();
    const { range, marked } = composition;
    const selection = root.ownerDocument.getSelection();
    const node = selection?.focusNode;
    if (!range || !marked || !selection || !(node instanceof Text)) return;
    const start = wordPaperPoint(root, node, 0);
    if (!start || start.paragraphId !== range.start.paragraphId) return;
    const offset = range.start.offset - start.offset;
    if (offset < 0 || !node.data.startsWith(marked, offset)
        || selection.focusOffset < offset || selection.focusOffset > offset + marked.length) return;
    const underline = root.ownerDocument.createRange();
    underline.setStart(node, offset);
    underline.setEnd(node, offset + marked.length);
    CSS.highlights.set('word-ime-marked', markedHighlight = new Highlight(underline));
  }, { signal });
  root.addEventListener('compositionend', event => {
    if (!composition || settleComposition) return;
    // On macOS, programmatic blur can echo the in-progress phonetic spelling
    // in an untrusted compositionend. Only discard that unchanged preedit
    // during a tool switch. Explicit keyboard commits have no handoff.
    const activeEditor = editing(event);
    const ending = composition;
    // A real mouse press can arrive in the next task, after the zero-delay
    // timer. Give only an implicit echo time to identify its destination.
    const pendingHandoff = !event.isTrusted && !ending.handoff && event.data === phoneticPreedit();
    // Blink still owns the native marked range until the event has returned.
    settleComposition = window.setTimeout(() => {
      if (ending !== composition) return;
      const echoedPreedit = !event.isTrusted && ending.handoff === event.data;
      const range = restoreComposition();
      if (range && event.data && activeEditor && !echoedPreedit && root.isConnected) options.input({ type: 'insertText', range, text: event.data, composed: true });
    }, pendingHandoff ? 40 : 0);
  }, { signal });
  root.addEventListener('beforeinput', event => {
    if (!editing(event)) return;
    if (event.isComposing && composition?.range) return;
    event.preventDefault();
    if (event.isComposing || composition) return;
    if (event.inputType === 'historyUndo' || event.inputType === 'historyRedo') {
      options.history(event.inputType === 'historyUndo' ? 'undo' : 'redo');
      return;
    }
    const range = wordPaperSelection(root);
    if (!range) return;
    const [target] = event.getTargetRanges();
    options.input({ type: event.inputType, text: event.data ?? '', range, ...optionalField('targetRange', target && paperRange(root, target)) });
  }, { signal });
  signal.addEventListener('abort', () => restoreComposition(), { once: true });

  return {
    get composing() { return Boolean(composition) },
    prepareHandoff,
    async finish() {
      if (!composition) return true;
      prepareHandoff();
      const active = root.ownerDocument.activeElement;
      if (active instanceof HTMLElement && root.contains(active)) active.blur();
      // Blur fires compositionend. Its queued handler restores the DOM and
      // enqueues the actual edit before we hand focus to a format control.
      await new Promise<void>(resolve => window.setTimeout(resolve, composition?.handoff && settleComposition ? 40 : 0));
      return !composition && !signal.aborted;
    },
    cancel: () => restoreComposition(),
    discard() {
      if (!composition) return;
      const active = root.ownerDocument.activeElement;
      if (active instanceof HTMLElement && root.contains(active)) active.blur();
      return restoreComposition();
    },
  };
}
