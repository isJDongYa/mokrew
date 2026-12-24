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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { findParagraphLocation } from './documentTree.js';
import type { WordPositionChange as Step } from '@mokrew/docx-shared/positions';
export { mapWordPoint } from '@mokrew/docx-shared/positions';

type Command = { kind: string; paragraphId?: string; nextParagraphId?: string; newParagraphId?: string;
  startOffset?: number; endOffset?: number; text?: string; expectedText?: string;
  startParagraphId?: string; endParagraphId?: string; targetParagraphId?: string; targetOffset?: number;
  replacementCandidate?: boolean; replacement?: string; ranges?: readonly (Omit<Command, 'kind' | 'ranges'> & { expected?: string })[];
  target?: { storyId?: string; tableId?: string; rowId?: string; cellId?: string; kind?: string } };
type Word = { blocks: readonly import('./documentAst.js').DocxBlock[]; trackChanges?: boolean };
const ranges = new Set(['word.editTextSelection', 'word.splitAtSelection', 'word.setRunFormat',
  'word.replaceTextAsRevision', 'word.transformText', 'word.joinParagraphs']);
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

export function splitsCharacter(text: string, index: number) {
  const before = text.charCodeAt(index - 1), after = text.charCodeAt(index);
  return before >= 0xD800 && before <= 0xDBFF && after >= 0xDC00 && after <= 0xDFFF;
}

// Both sides must be plain bases. Marks, selectors, joiners, surrogate
// pairs, Hangul composition, controls and non-integral offsets stay with ICU.
const plainBase=(n:number)=>(n>=0x20 && n<=0x7e) || (n>=0x4e00 && n<=0x9fff);
export function graphemeBoundary(text: string, index: number): boolean {
  return index === 0 || index === text.length ||
    Number.isInteger(index) && plainBase(text.charCodeAt(index-1)) && plainBase(text.charCodeAt(index)) ||
    graphemes.segment(text).containing(index)?.index === index;
}

// Page reads use half-open UTF-16 offsets. When a single grapheme exceeds
// the limit, return it whole so that the cursor always makes progress.
export function graphemePageEnd(text:string, start:number, maximum:number) {
  if (maximum >= text.length) return text.length;
  const segment = graphemes.segment(text).containing(maximum);
  if (!segment || segment.index === maximum) return maximum;
  return segment.index <= start ? segment.index + segment.segment.length : segment.index;
}

export function checkTextTarget(word: Word, command: Command) {
  const { kind, startOffset: start, endOffset: end, target, expectedText } = command;
  if (kind === 'word.replaceFoundRanges') {
    if (word.trackChanges) throw new Error('Stop tracking changes before replacing DOCX search results');
    const list = isList(command.ranges);
    if (!command.ranges || !list || command.ranges.length > 20_000) throw new TypeError('Invalid Word replacement preview');
    for (const range of command.ranges) {
      if (!range || typeof range !== 'object') throw new TypeError('Invalid Word replacement range');
      if (range.replacementCandidate === false) throw new Error('This DOCX search result is read-only');
      checkTextTarget(word, { kind:'word.editTextSelection', ...optionalField('paragraphId', range.paragraphId), ...optionalField('target', range.target),
        ...optionalField('expectedText', range.expectedText), ...optionalField('startOffset', range.startOffset), ...optionalField('endOffset', range.endOffset), ...optionalField('text', command.replacement) });
    }
    return;
  }
  if (kind === 'word.moveText') {
    for (const [id, offset] of [[command.startParagraphId, start], [command.endParagraphId, end],
      [command.targetParagraphId, command.targetOffset]] as const) {
      if (typeof id !== 'string' || typeof offset !== 'number') throw new TypeError('Invalid Word drag position');
      const point = findParagraphLocation(word.blocks, id);
      if (!point) throw new Error('Word paragraph was not found');
      if (!graphemeBoundary(point.paragraph.text, offset)) throw new RangeError('Word move splits a grapheme cluster');
    }
    return;
  }
  if (!ranges.has(kind)) return;
  const found = findParagraphLocation(word.blocks, command.paragraphId);
  if (!found) throw new Error('Word paragraph was not found');
  const text: string = found.paragraph.text;
  if (target !== undefined) {
    if (!target || typeof target !== 'object' || isList(target)) throw new TypeError('Invalid Word target');
    const actual: Record<string, string | undefined> = { kind: 'paragraph', storyId: 'word:story:body', tableId: found.tableId, rowId: found.rowId, cellId: found.cellId };
    for (const [key, value] of Object.entries(target)) {
      if (!Object.hasOwn(actual, key) || value !== actual[key]) throw new Error('Word edit target changed');
    }
  }
  if (kind === 'word.replaceTextAsRevision' && command.endParagraphId !== undefined) {
    const last = typeof command.endParagraphId === 'string' && findParagraphLocation(word.blocks, command.endParagraphId);
    if (!last || last.container !== found.container || last.index < found.index) throw new Error('Word revision range no longer matches its paragraphs');
    if (last.index !== found.index) {
      if (start === undefined || end === undefined || !graphemeBoundary(text, start)
        || !graphemeBoundary(last.paragraph.text, end)) throw new RangeError('Word range splits a grapheme cluster');
      if (typeof command.text === 'string' && /[\uD800-\uDFFF]/u.test(command.text)) throw new Error('Unpaired UTF-16 surrogate');
      if (expectedText !== undefined && found.container.slice(found.index, last.index + 1)
        .map((block, index) => 'text' in block ? block.text?.slice(index ? 0 : start, block === last.paragraph ? end : undefined) : undefined).join('\n') !== expectedText)
        throw new Error('Word selection text changed');
      return;
    }
  }
  if (expectedText !== undefined && (typeof expectedText !== 'string' || start === undefined || end === undefined
    || text.slice(start, end) !== expectedText)) throw new Error('Word selection text changed');
  if (typeof command.text === 'string' && /[\uD800-\uDFFF]/u.test(command.text)) throw new Error('Unpaired UTF-16 surrogate');
  for (const offset of start === end ? [start] : [start, end]) {
    if (offset === undefined || offset <= 0 || offset >= text.length) continue;
    if (splitsCharacter(text, offset)) throw new RangeError('Word range splits a UTF-16 character');
    if (kind !== 'word.setRunFormat' && !graphemeBoundary(text,offset))
      throw new RangeError('Word range splits a grapheme cluster');
  }
}

export function textPositionChanges(before: Word, after: Word, command: Command): readonly Step[] {
  const { kind, paragraphId, nextParagraphId, newParagraphId, startOffset, endOffset } = command;
  if (kind === 'word.replaceFoundRanges' && command.ranges) {
    // Each group is applied right to left against offsets in the original paragraph.
    if (command.replacement === undefined) throw new TypeError('Missing Word replacement text');
    const inserted = command.replacement.length;
    return command.ranges.map(range => {
      const {paragraphId, startOffset: start, endOffset: end} = range;
      if (paragraphId === undefined || start === undefined || end === undefined) throw new TypeError('Incomplete Word replacement range');
      return Object.freeze({ kind:'text' as const, paragraphId, start, end, inserted });
    })
      .sort((a,b) => b.start-a.start);
  }
  if (!paragraphId || !ranges.has(kind) || kind === 'word.setRunFormat') return [];
  const old = findParagraphLocation(before.blocks, paragraphId)?.paragraph;
  const current = findParagraphLocation(after.blocks, paragraphId)?.paragraph;
  if (!old || !current) return [];
  if (kind === 'word.replaceTextAsRevision' && command.endParagraphId && command.endParagraphId !== paragraphId) {
    // Deleted runs and paragraph boundaries remain in the markup story.
    const at = old.text.length;
    return [Object.freeze({ kind:'text', paragraphId, start:at, end:at, inserted:current.text.length - at })];
  }
  const start = kind === 'word.joinParagraphs' ? old.text.length : startOffset;
  const end = kind === 'word.joinParagraphs' ? start : endOffset;
  if (start === undefined || end === undefined) return [];
  if (kind === 'word.splitAtSelection' && newParagraphId) {
    return [Object.freeze({ kind:'split', paragraphId, nextParagraphId:newParagraphId, start, end, inserted:0 })];
  }
  if (kind === 'word.joinParagraphs' && nextParagraphId) {
    return [Object.freeze({ kind:'join', paragraphId, nextParagraphId, start, end, inserted:0 })];
  }
  const inserted = current.text.length - old.text.length + end - start;
  if (inserted < 0 || kind === 'word.splitAtSelection') return [];
  return [Object.freeze({ kind:'text', paragraphId, start, end, inserted })];
}
