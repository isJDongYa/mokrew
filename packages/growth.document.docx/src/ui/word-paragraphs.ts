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
import { nativeWordIdValue } from '@mokrew/docx-shared/positions';
import { optionalField, itemAt, records as list, type Fields } from '@mokrew/contracts/field-values';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordPageStory } from './word-page-story.js';
import { isWordTextEditable } from './word-format-controls.js';

export type WordParagraphIndex = {
  wordNodes: Map<string, Fields>;
  wordTextBoxParagraphs: Map<string, { drawingId: string; index: number }>;
  wordControlParagraphs: Map<string, Fields>;
  wordPageStoryParagraphs: Map<string, { target: WordPageStory; index: number }>;
  wordNoteParagraphs: Map<string, { noteType: 'footnote' | 'endnote'; noteId: string; paragraph: number }>;
};

export function wordParagraphSelection(paragraphId: string, start: number, end: number, repeatedOnPage?: number): WordHistorySelection {
  return { start: { paragraphId, offset: start, ...optionalField('repeatedOnPage', repeatedOnPage) }, end: { paragraphId, offset: end, ...optionalField('repeatedOnPage', repeatedOnPage) } };
}

export function wordBoxParagraphId(drawingId: string, index: number): string {
  return drawingId + '/paragraph/' + index;
}

export function wordNoteParagraphId(type: string, id: string, paragraph: number): string {
  return 'word:' + type + ':' + id + '/paragraph/' + paragraph;
}

export function pageStoryParagraphId(target: WordPageStory, index: number): string {
  return target.sectionId + '/' + target.story + '/' + target.type + '/' + index;
}

export function newWordParagraphId(): string {
  const value = itemAt(crypto.getRandomValues(new Uint32Array(1)), 0);
  return 'word:para:' + nativeWordIdValue(value).toString(16).toUpperCase();
}

export function wordBodySiblings(blocks: Fields[], id: string): Fields[] | undefined {
  if (blocks.some(block => block.id === id)) return blocks;
  for (const block of blocks) if (block.type === 'table') {
    for (const row of list(block.rows)) for (const cell of list(row.cells)) {
      const candidate = wordBodySiblings(list(cell.blocks), id);
      if (candidate) return candidate;
    }
  }
  return undefined;
}

export const wordClipboardText = (item: Fields | undefined) =>
  isWordTextEditable(list(item?.runs).map(({ href: _href, ...run }) => run));
