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
import type { Fields } from '@mokrew/contracts/field-values';
import { officeFontFamily, type OfficeTypography } from '@mokrew/document/ui/office-typography';
import { paintWordFontHover } from './word-font-hover.js';
import { wordPaperSelection, type WordHistorySelection } from './word-paper-input.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import type { TargetHost } from './word-selection-target.js';
import { wordFragmentEnd } from './word/render/word-paragraph-flow.js';

export type FormatPreviewHost = Pick<TargetHost, 'documentRoot' | 'wordEditable' | 'signal' | 'paragraphs'> & {
  readonly file: { id: string; revision: number; cursor: number } | undefined;
  readonly interaction: number;
  readonly typography: OfficeTypography | undefined;
  currentWordRange(): WordHistorySelection | undefined;
  refine(cursor: number, selection: WordHistorySelection): void;
  place(range: WordHistorySelection, reveal: boolean): boolean | undefined;
};

export function wordFormatPreview(host: FormatPreviewHost) {
  const { documentRoot, wordEditable, currentWordRange, signal } = host;
  const { wordNodes } = host.paragraphs;
  const paper = documentRoot.ownerDocument;
  let wordColorPreview: Highlight | undefined;
  let restoreWordFontHover: (() => void) | undefined;
  let wordColorTarget: { selection: WordHistorySelection; dom?: Range; original?: StaticRange; revision: number } | undefined;
  function holdWordColorTarget() {
    const selection = currentWordRange();
    const revision = host.file?.revision;
    if (signal.aborted || !selection || revision === undefined) return;
    const active = paper.getSelection();
    const dom = active?.rangeCount && !active.isCollapsed && wordPaperSelection(documentRoot) ? active.getRangeAt(0).cloneRange() : undefined;
    const original = dom && new StaticRange({ startContainer: dom.startContainer, startOffset: dom.startOffset,
      endContainer: dom.endContainer, endOffset: dom.endOffset });
    const target = wordColorTarget = { selection, ...optionalField('dom', dom), ...optionalField('original', original), revision };
    const owner = host.file?.id;
    const interaction = host.interaction;
    const isCurrent = () => !signal.aborted && wordColorTarget === target && host.file?.id === owner
      && host.file?.revision === revision && wordEditable() && host.interaction === interaction
      && documentRoot.isConnected && !!documentRoot.getClientRects().length;
    const release = () => {
      if (wordColorTarget !== target) return;
      // Commit callbacks run through app.act in a microtask. Keep the captured direction until
      // the command has read its undo selection, including when focus was in a color input.
      queueMicrotask(() => {
        if (wordColorTarget !== target) return;
        if (isCurrent()) host.place(target.selection, true);
        queueMicrotask(() => { if (wordColorTarget === target) wordColorTarget = undefined });
      });
    };
    const cursor=host.file?.cursor;
    const selectLink=(id:string,start:number,end:number)=>{
      if(signal.aborted || !wordEditable() || !host.file || host.file.id!==owner || cursor===undefined
        || host.file.cursor!==cursor+1 || host.file.revision===revision || !wordNodes.has(id)
        || !documentRoot.getClientRects().length || wordColorTarget!==target)return;
      const range=wordParagraphSelection(id,start,end);
      host.refine(host.file.cursor,range);
      host.place(range,true);
    };
    return Object.assign(release, { isCurrent,selectLink });
  }
  function previewWordFont(format?: Fields, paragraph = false): void {
    restoreWordFontHover?.();
    restoreWordFontHover = undefined;
    if (signal.aborted || !format || !Object.keys(format).length || !wordColorTarget || wordColorTarget.revision !== host.file?.revision) return;
    const { original, selection } = wordColorTarget;
    const range = paper.createRange();
    if (paragraph) {
      const resolve = (point: WordHistorySelection['start']) => [...documentRoot.querySelectorAll<HTMLElement>(
        '[data-paragraph="' + CSS.escape(point.paragraphId) + '"]')].find(node =>
        !node.closest('[hidden],[data-word-repeated-header]') && node.getClientRects().length && point.offset <= wordFragmentEnd(node));
      const first = resolve(selection.start);
      const last = resolve(selection.end);
      if (!first || !last) return;
      range.setStart(first, 0);
      range.setEnd(last, last.childNodes.length);
    } else if (original && documentRoot.contains(original.startContainer) && documentRoot.contains(original.endContainer)) {
      range.setStart(original.startContainer, original.startOffset);
      range.setEnd(original.endContainer, original.endOffset);
    } else return;
    restoreWordFontHover = paintWordFontHover(range, typeof format.fontFamily === 'string'
      ? { ...format, fontFamily: officeFontFamily(format.fontFamily, host.typography) } : format);
  }

  function previewWordColor(color?: string): void {
    if (!CSS.highlights) return;
    if (wordColorPreview && CSS.highlights.get('word-color-preview') === wordColorPreview) CSS.highlights.delete('word-color-preview');
    wordColorPreview = undefined;
    documentRoot.style.removeProperty('--word-preview-color');
    if (!color || signal.aborted) return;
    const selection = paper.getSelection();
    const direct = selection?.rangeCount && !selection.isCollapsed && wordPaperSelection(documentRoot) ? selection.getRangeAt(0) : undefined;
    const held = wordColorTarget?.revision === host.file?.revision ? wordColorTarget?.dom : undefined;
    const range = direct ?? held;
    if (!range || !documentRoot.contains(range.commonAncestorContainer)) return;
    documentRoot.style.setProperty('--word-preview-color', color);
    CSS.highlights.set('word-color-preview', wordColorPreview = new Highlight(range.cloneRange()));
  }
  signal.addEventListener('abort', () => {
    wordColorTarget = undefined;
    previewWordColor();
    previewWordFont();
  }, { once: true });

  return {
    holdWordColorTarget, previewWordFont, previewWordColor,
    get heldRange() {
      return wordColorTarget && wordColorTarget.revision === host.file?.revision ? wordColorTarget.selection : undefined;
    },
  };
}
