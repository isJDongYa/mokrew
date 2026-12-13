import { findParagraphLocation } from './documentTree.js';

type Command = { kind: string; paragraphId?: string; nextParagraphId?: string; newParagraphId?: string;
  startOffset?: number; endOffset?: number; text?: string; expectedText?: string;
  replacement?: string; ranges?: readonly (Omit<Command, 'kind' | 'ranges'> & { expected?: string })[];
  target?: { storyId?: string; tableId?: string; rowId?: string; cellId?: string; kind?: string } };
type Word = { blocks: readonly unknown[] };
type Point = { paragraphId: string; offset: number; affinity?: 'backward' | 'forward' };
type Step = Readonly<{ kind: 'text' | 'split' | 'join'; paragraphId: string; start: number; end: number;
  inserted: number; nextParagraphId?: string }>;
const ranges = new Set(['word.editTextSelection', 'word.splitAtSelection', 'word.setRunFormat',
  'word.replaceTextAsRevision', 'word.transformText', 'word.joinParagraphs']);
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

export function splitsCharacter(text: string, index: number) {
  const before = text.charCodeAt(index - 1), after = text.charCodeAt(index);
  return before >= 0xD800 && before <= 0xDBFF && after >= 0xDC00 && after <= 0xDFFF;
}

export function graphemeBoundary(text: string, index: number): boolean {
  return index === 0 || index === text.length || graphemes.segment(text).containing(index)?.index === index;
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
    if (!Array.isArray(command.ranges) || command.ranges.length > 20_000) throw new TypeError('Invalid Word replacement preview');
    for (const range of command.ranges) {
      if (!range || typeof range !== 'object') throw new TypeError('Invalid Word replacement range');
      checkTextTarget(word, { kind:'word.editTextSelection', paragraphId:range.paragraphId, target:range.target,
        expectedText:range.expectedText, startOffset:range.startOffset, endOffset:range.endOffset, text:command.replacement });
    }
    return;
  }
  if (!ranges.has(kind)) return;
  const found = findParagraphLocation(word.blocks, command.paragraphId);
  if (!found) throw new Error('Word paragraph was not found');
  const text: string = found.paragraph.text;
  if (target !== undefined) {
    if (!target || typeof target !== 'object' || Array.isArray(target)) throw new TypeError('Invalid Word target');
    const actual = { kind: 'paragraph', storyId: 'word:story:body', tableId: found.tableId, rowId: found.rowId, cellId: found.cellId };
    for (const [key, value] of Object.entries(target)) {
      if (!Object.hasOwn(actual, key) || value !== actual[key as keyof typeof actual]) throw new Error('Word edit target changed');
    }
  }
  if (expectedText !== undefined && (typeof expectedText !== 'string' || start === undefined || end === undefined
    || text.slice(start, end) !== expectedText)) throw new Error('Word selection text changed');
  if (typeof command.text === 'string' && /[\uD800-\uDFFF]/u.test(command.text)) throw new Error('Unpaired UTF-16 surrogate');
  for (const offset of [start, end]) {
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
    const inserted = command.replacement!.length;
    return command.ranges.map(range => Object.freeze({ kind:'text' as const,
      paragraphId:range.paragraphId!, start:range.startOffset!, end:range.endOffset!, inserted }))
      .sort((a,b) => b.start-a.start);
  }
  if (!paragraphId || !ranges.has(kind) || kind === 'word.setRunFormat') return [];
  const old = findParagraphLocation(before.blocks, paragraphId)?.paragraph;
  const current = findParagraphLocation(after.blocks, paragraphId)?.paragraph;
  if (!old || !current) return [];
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

export function mapWordPoint(point: Point, changes: readonly Step[]): Point {
  let { paragraphId, offset } = point;
  const forward = point.affinity !== 'backward';
  for (const change of changes) {
    if (change.kind === 'join') {
      if (paragraphId === change.nextParagraphId) {
        paragraphId = change.paragraphId;
        offset += change.start;
      }
      continue;
    }
    if (paragraphId !== change.paragraphId || offset < change.start || offset === change.start && !forward) continue;
    if (change.kind === 'split' && change.nextParagraphId) {
      if (offset < change.end && !forward) offset = change.start;
      else {
        paragraphId = change.nextParagraphId;
        offset = Math.max(0, offset - change.end);
      }
    } else if (offset >= change.end) offset += change.inserted - (change.end - change.start);
    else offset = change.start + (forward ? change.inserted : 0);
  }
  return Object.freeze({ ...point, paragraphId, offset });
}
