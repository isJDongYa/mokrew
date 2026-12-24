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
import { object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { replaceRunText } from '@mokrew/document/ui/document-inline';
import { wordClipboardMarkup } from './word-clipboard.js';
import type { WordQuickSelection } from './word-context-menu.js';
import { wordPaperSelection, type WordHistorySelection } from './word-paper-input.js';
import { wordNoteParagraphId, wordParagraphSelection, type WordParagraphIndex } from './word-paragraphs.js';
import { plainWordSelection } from './word-reading-tools.js';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';

export function createWordSelectionSurface(documentRoot: HTMLElement,
  { wordNodes, wordNoteParagraphs }: WordParagraphIndex, wordEditable: () => boolean) {
  const { ownerDocument } = documentRoot;

  function bodyParagraph(node: Node | null): HTMLElement | undefined {
    const paragraph = (node instanceof Element ? node : node?.parentElement)?.closest<HTMLElement>('p[data-paragraph], [data-word-paper-text]');
    return paragraph && documentRoot.contains(paragraph) && (!paragraph.closest('.word-page-notes') || wordNoteParagraphs.has(paragraph.dataset.paragraph ?? ''))
      ? paragraph : undefined;
  }

  function visibleAnchor(rect: DOMRect): DOMRect | undefined {
    const viewport = documentRoot.getBoundingClientRect();
    const left = Math.max(rect.left, viewport.left);
    const top = Math.max(rect.top, viewport.top);
    const right = Math.min(rect.right, viewport.right);
    const bottom = Math.min(rect.bottom, viewport.bottom);
    if (right >= left && bottom > top && documentRoot.isConnected) return new DOMRect(left, top, right - left, bottom - top);
    return undefined;
  }

  function mountNotes(pages: HTMLElement[], word: Fields): void {
    const editable = wordEditable() && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true;
    const notes = new Map(['footnote', 'endnote'].flatMap(type => list(word[type + 's'])
      .map(note => [type + ':' + text(note.id), list(note.blocks).filter(block => block.type === 'paragraph' && block.inParagraph !== true)] as const)));
    for (const page of pages) for (const node of page.querySelectorAll<HTMLElement>('[data-word-note-paragraph]')) {
      delete node.dataset.inlineEditable;
      if (!editable) { delete node.dataset.wordPaperText; continue }
      const key = node.closest<HTMLElement>('[data-word-note-key]')?.dataset.wordNoteKey ?? '';
      const [noteType, noteId] = key.split(':');
      const paragraph = Number(node.dataset.wordNoteParagraph);
      const block = notes.get(key)?.[paragraph];
      if (!block || !noteId || (noteType !== 'footnote' && noteType !== 'endnote')) continue;
      const id = wordNoteParagraphId(noteType, noteId, paragraph);
      node.dataset.paragraph = id;
      node.dataset.wordPaperText = '';
      wordNodes.set(id, { ...block, id });
      wordNoteParagraphs.set(id, { noteType, noteId, paragraph });
    }
  }

  function read(mode: 'selection' | 'caret' | 'context' = 'selection', event?: MouseEvent): WordQuickSelection | undefined {
    if (!wordEditable()) return;
    const inline = event ? event.target : ownerDocument.activeElement;
    if (inline instanceof HTMLTextAreaElement && inline.matches('.document-inline-input') && documentRoot.contains(inline)) {
      const owner = bodyParagraph(inline);
      const id = owner?.dataset.paragraph;
      const paragraph = id && wordNodes.get(id);
      if (!id || !paragraph) return;
      const start = inline.selectionStart, end = inline.selectionEnd;
      const rect = inline.getBoundingClientRect();
      const x = event ? Math.max(0, Math.min(rect.width - 1, event.clientX - rect.left)) : 0;
      const y = event ? Math.max(0, Math.min(rect.height - 1, event.clientY - rect.top)) : 0;
      const source = { ...paragraph, text: inline.value,
        runs: replaceRunText(list(paragraph.runs), inline.value) };
      return { range: { ...wordParagraphSelection(id, start, end), backward: inline.selectionDirection === 'backward' },
        parts: [{ paragraph: source, start, end }], plain: inline.value.slice(start, end), html: '',
        anchor: () => {
          if (!inline.isConnected) return;
          const current = inline.getBoundingClientRect();
          return visibleAnchor(new DOMRect(current.left + x, current.top + y, 1, 14));
        } };
    }
    const live = ownerDocument.getSelection();
    let source = live?.rangeCount ? live.getRangeAt(0) : undefined;
    if (mode === 'context' && event && (!source || source.collapsed || event.button === 2 && ![...source.getClientRects()].some(rect =>
      event.clientX >= rect.left - 1 && event.clientX <= rect.right + 1 && event.clientY >= rect.top && event.clientY <= rect.bottom))) {
      const caret = ownerDocument.caretRangeFromPoint(event.clientX, event.clientY);
      if (!caret || !bodyParagraph(caret.startContainer)) return;
      source = caret;
      live?.setBaseAndExtent(caret.startContainer, caret.startOffset, caret.startContainer, caret.startOffset);
    }
    if (!source || mode === 'selection' && source.collapsed) return;
    const first = bodyParagraph(source.startContainer), last = bodyParagraph(source.endContainer);
    if (!first?.dataset.paragraph || !last?.dataset.paragraph) return;
    const firstId = first.dataset.paragraph, lastId = last.dataset.paragraph;
    const start = wordSourceOffset(first, { node: source.startContainer, offset: source.startOffset });
    const end = wordSourceOffset(last, { node: source.endContainer, offset: source.endOffset });
    const selected = source.cloneRange();
    const backward = live?.direction === 'backward';
    const ids = firstId === lastId ? [firstId] : [...new Set([...documentRoot.querySelectorAll<HTMLElement>('p[data-paragraph]')]
      .filter(node => bodyParagraph(node) === node && selected.intersectsNode(node)).flatMap(node => node.dataset.paragraph ?? []))];
    const parts = ids.flatMap(paragraphId => {
      const paragraph = wordNodes.get(paragraphId);
      if (!paragraph) return [];
      const from = paragraphId === firstId ? start : 0;
      const to = paragraphId === lastId ? end : text(paragraph.text).length;
      return from < to || selected.collapsed ? [{ paragraph, start: from, end: to }] : [];
    });
    if (!parts.length) return;
    return { range: wordPaperSelection(documentRoot) ?? { start: { paragraphId: firstId, offset: start }, end: { paragraphId: lastId, offset: end }, backward },
      parts, plain: plainWordSelection(documentRoot, live), html: wordClipboardMarkup(live, wordNodes),
      anchor: () => {
        const rectangles = [...selected.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0);
        const rect = backward ? rectangles[0] : rectangles.at(-1);
        return rect && visibleAnchor(rect);
      } };
  }

  function visibleTextRange(): WordHistorySelection | undefined {
    const selection = ownerDocument.getSelection();
    if (selection?.rangeCount && documentRoot.contains(selection.anchorNode) && documentRoot.contains(selection.focusNode)) {
      const range = selection.getRangeAt(0);
      const point = (node: Node, offset: number) => {
        const owner = bodyParagraph(node);
        return owner?.dataset.paragraph && !owner.closest('.word-page-story,.word-page-notes,[data-word-repeated-header]')
          ? { paragraphId: owner.dataset.paragraph, offset: wordSourceOffset(owner,{ node, offset }) } : undefined;
      };
      const start = point(range.startContainer, range.startOffset);
      const end = point(range.endContainer, range.endOffset);
      if (start && end) return { start, end,
        backward: selection.anchorNode !== range.startContainer || selection.anchorOffset !== range.startOffset };
    }
    return undefined;
  }
  // Page virtualization can change the topmost visible page while the caret stays in another section.
  function focusElement(): HTMLElement | undefined {
    const focus = ownerDocument.getSelection()?.focusNode;
    const owner = focus instanceof HTMLElement ? focus : focus?.parentElement;
    if (owner && documentRoot.contains(owner) && owner.closest('[data-paragraph]')) return owner;
    return undefined;
  }
  function sectionAt(node?: Element): string | undefined {
    return node?.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection
      || node?.closest<HTMLElement>('.office-page[data-section]')?.dataset.section;
  }
  return { bodyParagraph, visibleAnchor, mountNotes, read, visibleTextRange, focusElement, sectionAt };
}
