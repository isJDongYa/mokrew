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
import { optionalField, itemAt, object as field, records } from '@mokrew/contracts/field-values';
import { wordReadOnlyPermission } from '@mokrew/docx-shared/permissions';
type Field = Record<string, unknown>;
type Block = Field & { type: string; id?: string; text?: string };
type Side = { id?: string; text: string };
type Span = { start: number; end: number };
type Owner = { paragraphId: string; expected: string };
type RunEdit = Field & { text: string };

export type WordComparisonEdit =
  | (Owner & Span & { kind: 'text'; runs: RunEdit[] })
  | (Owner & Span & { kind: 'run-format'; format: Field })
  | (Owner & { kind: 'paragraph-format'; format: Field })
  | (Owner & { kind: 'delete-paragraph' })
  | (Owner & { kind: 'move-paragraph'; beforeId?:string; afterId?:string })
  | { kind: 'insert-paragraph'; beforeId?: string; afterId?: string; runs: RunEdit[]; format: Field; paragraphId: string };

type ChangeType = WordComparisonEdit['kind'] | 'structure';
type FormatDifference = { name: string; before: unknown; after: unknown };
type Change = { id: string; kind: ChangeType; row: number; left?: Span; right?: Span; before: string; after: string;
  areas?: string[]; mergeable: boolean; properties?: FormatDifference[] };
type Row = { left?: Side; right?: Side; kind: 'paragraph' | 'table' | 'story' | 'object' };
type Counterpart = { settings?:unknown; editableRanges?:unknown; blocks?: unknown; revisions?: unknown; comments?: unknown; bookmarks?: unknown; sections?: unknown; footnotes?: unknown; endnotes?: unknown };
type Token = Span & { text: string };
type Match = [number, number];

const blocks = (value: unknown): Block[] => records(value).filter((node): node is Block =>
  typeof node.type === 'string' && (node.id === undefined || typeof node.id === 'string')
  && (node.text === undefined || typeof node.text === 'string'));
const string = (value: unknown): string => typeof value === 'string' ? value : '';
const chars = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
const words = new Intl.Segmenter(undefined, { granularity: 'word' });
const runFormatKeys = ['bold', 'italic', 'strike', 'underlineStyle', 'color', 'fontFamily', 'fontSize',
  'verticalAlign', 'highlightName', 'characterSpacing'] as const;
const paragraphFormatKeys = ['alignment', 'spaceBefore', 'spaceAfter', 'leftIndent', 'rightIndent', 'firstLineIndent', 'hangingIndent',
  'lineSpacing', 'lineRule', 'keepWithNext', 'keepLines', 'widowControl', 'pageBreakBefore'] as const;
const plainRunKeys = ['href', 'field', 'math', 'break', 'noteReference', 'storyReferenceMark', 'noteSeparatorMark',
  'symbol', 'image', 'bitmap', 'ruby', 'dynamicBlock', 'formField', 'lastRenderedPageBreak', 'revision'];

function tokens(text: string, granularity: 'word' | 'character'): Token[] {
  if (granularity === 'character') return [...chars.segment(text)].map(({ segment, index }) => ({ text: segment, start: index, end: index + segment.length }));
  const result: Token[] = [];
  // Retain identifiers and times such as SR-18 and 07:30 as independently selectable units.
  for (const token of text.matchAll(/[\p{L}\p{M}\p{N}]+(?:[’':./_\-][\p{L}\p{M}\p{N}]+)*|\s+|[^\s]/gu)) {
    const start = token.index;
    const segments = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}]/u.test(token[0]) ? [...words.segment(token[0])] : [];
    if (segments.length) {
      result.push(...segments.map(({ segment, index }) => ({ text: segment, start: start + index, end: start + index + segment.length })));
    } else {
      result.push({ text: token[0], start, end: start + token[0].length });
    }
  }
  return result;
}

function matched<T, U>(left: readonly T[], right: readonly U[], equal: (a: T, b: U) => boolean): Match[] {
  const size = (left.length + 1) * (right.length + 1);
  if (size > 2_000_000) {
    const pairs: Match[] = [];
    let first = 0;
    while (first < left.length && first < right.length && equal(itemAt(left, first), itemAt(right, first))) {
      pairs.push([first, first]);
      first++;
    }
    let a = left.length, b = right.length;
    const trailing: Match[] = [];
    while (a > first && b > first && equal(itemAt(left, a - 1), itemAt(right, b - 1))) trailing.push([--a, --b]);
    return [...pairs, ...trailing.reverse()];
  }
  const columns = right.length + 1;
  const distance = new Uint32Array(size);
  for (let a = left.length - 1; a >= 0; a--) for (let b = right.length - 1; b >= 0; b--) {
    const index = a * columns + b;
    distance[index] = equal(itemAt(left, a), itemAt(right, b)) ? 1 + itemAt(distance, index + columns + 1)
      : Math.max(itemAt(distance, index + columns), itemAt(distance, index + 1));
  }
  const result: Match[] = [];
  let a = 0, b = 0;
  while (a < left.length && b < right.length) {
    if (equal(itemAt(left, a), itemAt(right, b))) result.push([a++, b++]);
    else if (itemAt(distance, (a + 1) * columns + b) >= itemAt(distance, a * columns + b + 1)) a++;
    else b++;
  }
  return result;
}

function walkGaps<T, U>(left: readonly T[], right: readonly U[], anchors: Match[],
  pair: (a: number, b: number) => void, gap: (leftStart: number, leftEnd: number, rightStart: number, rightEnd: number) => void): void {
  let leftStart = 0, rightStart = 0;
  for (const [leftEnd, rightEnd] of [...anchors, [left.length, right.length] as const]) {
    if (leftStart < leftEnd || rightStart < rightEnd) gap(leftStart, leftEnd, rightStart, rightEnd);
    if (leftEnd < left.length) pair(leftEnd, rightEnd);
    leftStart = leftEnd + 1;
    rightStart = rightEnd + 1;
  }
}

function exact(a: Block, b: Block): boolean {
  if (a.type !== b.type) return false;
  if (a.type === 'paragraph') return a.text === b.text;
  if (a.type === 'table') return JSON.stringify(tableShape(a)) === JSON.stringify(tableShape(b));
  return objectDescription(a) === objectDescription(b);
}

function comparable(a: Block, b: Block): boolean {
  if (exact(a, b)) return true;
  if (a.type === 'table' && b.type === 'table') return true;
  if (a.type !== 'paragraph' || b.type !== 'paragraph') return false;
  const base = new Set(tokens((a.text ?? '').slice(0, 700), 'word').map(item => item.text.toLowerCase()).filter(value => /[\p{L}\p{N}]/u.test(value)));
  const modified = new Set(tokens((b.text ?? '').slice(0, 700), 'word').map(item => item.text.toLowerCase()).filter(value => /[\p{L}\p{N}]/u.test(value)));
  let common = 0;
  for (const word of base) if (modified.has(word)) common++;
  return common > 0 && common / Math.max(base.size, modified.size) >= .45;
}

function tableShape(block: Block): unknown[] {
  return records(block.rows).map(row => records(row.cells).map(cell => [cell.gridSpan, cell.verticalMerge, cell.gridColumnIndex]));
}

function blockText(block: Block): string {
  if (block.type === 'paragraph') return block.text ?? '';
  if (block.type === 'table') return records(block.rows).map(row => records(row.cells)
    .map(cell => blocks(cell.blocks).map(blockText).join('\n')).join('   |   ')).join('\n');
  return objectDescription(block);
}

function objectDescription(block: Block): string {
  return string(block.text ?? block.title ?? block.alt ?? block.description ?? block.altText ?? block.sourceKind) || block.type;
}

function objectIdentity(block: Block): unknown[] {
  return [objectDescription(block), block.resourceId, block.width, block.height, block.sourceKind];
}

function comparableFormat(source: Field, keys: readonly string[]): Field {
  return Object.fromEntries(keys.flatMap(key => source[key] === undefined ? [] : [[key, source[key]]]));
}

function differenceFormat(before: Field, after: Field, keys: readonly string[], fallback: (name: string) => unknown): Field | undefined {
  return Object.fromEntries(keys.flatMap(name => JSON.stringify(before[name]) === JSON.stringify(after[name]) ? []
    : [[name, after[name] ?? fallback(name)]]));
}

function plain(para: Block): boolean {
  return records(para.runs).every(run => !plainRunKeys.some(key => run[key] !== undefined));
}

function newRuns(para: Block, start = 0, end = (para.text ?? '').length): RunEdit[] {
  let cursor = 0;
  return records(para.runs).flatMap(run => {
    const text = string(run.text);
    const from = Math.max(0, start - cursor);
    const to = Math.min(text.length, end - cursor);
    cursor += text.length;
    if (to <= from) return [];
    return [{ text: text.slice(from, to), ...comparableFormat(field(run.directFormat), runFormatKeys) }];
  });
}

function range(tokens: Token[], start: number, end: number, length: number): Span {
  const from = tokens[start]?.start ?? length;
  return { start: from, end: end > start ? itemAt(tokens, end - 1).end : from };
}
function side(block: Block): Side { return { ...(block.id ? { id: block.id } : {}), text: blockText(block) } }

function protectedParagraphIds(raw: Counterpart): Set<string> {
  const ids = new Set<string>();
  for (const mark of [...records(raw.revisions), ...records(raw.comments), ...records(raw.bookmarks)]) {
    for (const key of ['paragraphId', 'startParagraphId', 'endParagraphId', 'referenceParagraphId']) {
      if (typeof mark[key] === 'string') ids.add(mark[key]);
    }
  }
  return ids;
}

export function compareWordDocuments(original: Counterpart, revised: Counterpart, rawOriginal: Counterpart,
  granularity: 'word' | 'character' = 'word') {
  const rows: Row[] = [];
  const changes: Change[] = [];
  const edits = new Map<string, WordComparisonEdit>();
  const protectedIds = protectedParagraphIds(rawOriginal);
  const permissions=wordReadOnlyPermission(rawOriginal);

  function add(row: number, kind: ChangeType, before: string, after: string, edit?: WordComparisonEdit, left?: Span, right?: Span,
    properties?: FormatDifference[]): void {
    if (edit && permissions && !permissions.comparison(edit)) edit = undefined;
    const id = 'word-change-' + (changes.length + 1);
    changes.push({ id, kind, row, ...optionalField('left', left), ...optionalField('right', right), before, after, mergeable: Boolean(edit), ...(properties?.length ? { properties } : {}) });
    if (edit) edits.set(id, edit);
  }

  function matchParagraph(a: Block, b: Block): void {
    const startChange=changes.length;
    const row = rows.push({ left: side(a), right: side(b), kind: 'paragraph' }) - 1;
    const before = a.text ?? '', after = b.text ?? '';
    const owner = a.id && !protectedIds.has(a.id) ? { paragraphId: a.id, expected: before } : undefined;
    const editable = owner && plain(a) && plain(b) ? owner : undefined;
    const base = tokens(before, granularity), modified = tokens(after, granularity);
    const tooLarge = (base.length + 1) * (modified.length + 1) > 2_000_000;
    if (before !== after) walkGaps(base, modified, matched(base, modified, (left, right) => left.text === right.text), () => {},
      (aStart, aEnd, bStart, bEnd) => {
        const left = range(base, aStart, aEnd, before.length), right = range(modified, bStart, bEnd, after.length);
        add(row, 'text', before.slice(left.start, left.end), after.slice(right.start, right.end),
          editable && !tooLarge ? { kind: 'text', ...editable, ...left, runs: newRuns(b, right.start, right.end) } : undefined, left, right);
      });
    if (before === after) {
      const spans = (position: Block) => {
        let at = 0;
        return records(position.runs).flatMap(run => {
          const start = at;
          at += string(run.text).length;
          return at > start ? [{ run, start, end: at }] : [];
        });
      };
      const aRuns = spans(a), bRuns = spans(b);
      let indexA = 0, indexB = 0;
      while (indexA < aRuns.length && indexB < bRuns.length) {
        const leftRun = itemAt(aRuns, indexA), rightRun = itemAt(bRuns, indexB);
        const start = Math.max(leftRun.start, rightRun.start), end = Math.min(leftRun.end, rightRun.end);
        const left = leftRun.run, right = rightRun.run;
        const patch = differenceFormat(field(left.directFormat), field(right.directFormat), runFormatKeys,
          name => right[name] ?? ({ bold: false, italic: false, strike: false, underlineStyle: 'none', verticalAlign: 'baseline', highlightName: 'none', characterSpacing: 0 })[name]);
        if (patch && Object.keys(patch).length) add(row, 'run-format', before.slice(start, end), after.slice(start, end),
          editable && Object.values(patch).every(value => value !== undefined) ? { kind: 'run-format', ...editable, start, end, format: patch } : undefined,
          { start, end }, { start, end }, Object.keys(patch).map(name => ({ name, before: left[name], after: right[name] })));
        if (left.href !== right.href) add(row, 'structure', string(left.href), string(right.href), undefined, { start, end }, { start, end });
        if (leftRun.end <= rightRun.end) indexA++;
        if (rightRun.end <= leftRun.end) indexB++;
      }
    }
    // A field result is also part of paragraph text. Keep ordinary edits in the
    // same paragraph visible when the user excludes field comparisons.
    function fieldRanges(p:Block) {
      let at=0;
      return records(p.runs).flatMap(run=>{
        const start=at;
        at+=string(run.text).length;
        return run.field ? [{start,end:at,instruction:string(run.field)}] : [];
      });
    }
    const fieldsA=fieldRanges(a), fieldsB=fieldRanges(b);
    if (fieldsA.length || fieldsB.length) {
      const inside=(s:Span|undefined,ranges:ReturnType<typeof fieldRanges>)=>s && s.start!==s.end &&
        ranges.some(r=>s.start>=r.start && s.end<=r.end);
      for(const c of changes.slice(startChange)) {
        if(inside(c.left,fieldsA)||inside(c.right,fieldsB))c.areas=['fields'];
      }
      for(let i=0;i<Math.max(fieldsA.length,fieldsB.length);i++) {
        const left=fieldsA[i],right=fieldsB[i];
        if(left?.instruction===right?.instruction)continue;
        add(row,'structure',left?.instruction??'',right?.instruction??'',undefined,
          left&&{start:left.start,end:left.end},right&&{start:right.start,end:right.end});
        itemAt(changes, changes.length - 1).areas=['fields'];
      }
    }
    const pFormat = differenceFormat(field(a.directParagraphFormat), field(b.directParagraphFormat), paragraphFormatKeys, () => null);
    if (pFormat && Object.keys(pFormat).length) add(row, 'paragraph-format', before, after, owner
      ? { kind: 'paragraph-format', ...owner, format: pFormat } : undefined, undefined, undefined,
    Object.keys(pFormat).map(name => ({ name, before: field(a.paragraphFormat)[name], after: field(b.paragraphFormat)[name] })));
  }

  function matchBlock(a: Block, b: Block): void {
    if (a.type === 'paragraph' && b.type === 'paragraph') {
      matchParagraph(a, b);
    } else if (a.type === 'table' && b.type === 'table' && exact(a, b)) {
      rows.push({ left: { text: '▦' }, right: { text: '▦' }, kind: 'table' });
      const startChange=changes.length;
      const originalRows = records(a.rows), revisedRows = records(b.rows);
      for (let y = 0; y < originalRows.length; y++) {
        const originalCells = records(itemAt(originalRows, y).cells), revisedCells = records(itemAt(revisedRows, y).cells);
        for (let x = 0; x < originalCells.length; x++) compareBlocks(blocks(itemAt(originalCells, x).blocks), blocks(itemAt(revisedCells, x).blocks), false);
      }
      for(const c of changes.slice(startChange)) if(!c.areas?.includes('tables')) c.areas=[...(c.areas??[]),'tables'];
    } else {
      const row = rows.push({ left: side(a), right: side(b), kind: a.type === 'table' ? 'table' : 'object' }) - 1;
      if (JSON.stringify(objectIdentity(a)) !== JSON.stringify(objectIdentity(b)) || a.type === 'table' && !exact(a, b)) {
        add(row, 'structure', blockText(a), blockText(b));
        if(a.type==='table'||b.type==='table')itemAt(changes, changes.length - 1).areas=['tables'];
      }
    }
  }

  function compareBlocks(a: Block[], b: Block[], body: boolean): void {
    walkGaps(a, b, matched(a, b, exact), (left, right) => matchBlock(itemAt(a, left), itemAt(b, right)), (aStart, aEnd, bStart, bEnd) => {
      const left = a.slice(aStart, aEnd), right = b.slice(bStart, bEnd);
      const aligned = matched(left, right, comparable);
      // A single paragraph between two stable neighbours is a replacement even if all of its wording changes.
      if (!aligned.length && left.length === 1 && right.length === 1 && itemAt(left, 0).type === 'paragraph' && itemAt(right, 0).type === 'paragraph') aligned.push([0, 0]);
      walkGaps(left, right, aligned, (x, y) => matchBlock(itemAt(left, x), itemAt(right, y)), (x, toX, y, toY) => {
        const previous = a.slice(0, aStart + x).findLast(block => block.type === 'paragraph');
        const following = a.slice(aStart + toX).find(block => block.type === 'paragraph');
        for (const old of left.slice(x, toX)) {
          const row = rows.push({ left: side(old), kind: old.type === 'paragraph' ? 'paragraph' : 'object' }) - 1;
          const safe = body && old.type === 'paragraph' && old.id && plain(old) && !protectedIds.has(old.id);
          add(row, old.type === 'paragraph' ? 'delete-paragraph' : 'structure', blockText(old), '', safe && old.id
            ? { kind: 'delete-paragraph', paragraphId: old.id, expected: old.text ?? '' } : undefined);
          if(old.type==='table')itemAt(changes, changes.length - 1).areas=['tables'];
        }
        for (const next of right.slice(y, toY)) {
          const row = rows.push({ right: side(next), kind: next.type === 'paragraph' ? 'paragraph' : 'object' }) - 1;
          const style = string(next.styleId);
          const safe = body && next.type === 'paragraph' && next.id && plain(next) && !style && (previous?.id || following?.id);
          add(row, next.type === 'paragraph' ? 'insert-paragraph' : 'structure', '', blockText(next), safe && next.id
            ? { kind: 'insert-paragraph', ...optionalField('afterId',previous?.id), ...optionalField('beforeId', following?.id), runs: newRuns(next),
              format: comparableFormat(field(next.directParagraphFormat), paragraphFormatKeys), paragraphId: next.id } : undefined);
          if(next.type==='table')itemAt(changes, changes.length - 1).areas=['tables'];
        }
      });
    });
  }

  const sourceBody=blocks(original.blocks), targetBody=blocks(revised.blocks);
  compareBlocks(sourceBody,targetBody,true);
  // Only pair unique, unchanged paragraphs in the body. Repeated labels,
  // changed run boundaries and table/story moves remain independent edits.
  function singles(body:Block[]) {
    const map=new Map<string,Block|undefined>();
    for(const p of body) if(p.type==='paragraph' && p.text?.trim())
      map.set(p.text,map.has(p.text)?undefined:p);
    return map;
  }
  const leftByText=singles(sourceBody),rightByText=singles(targetBody);
  const deleted=new Map(changes.filter(c=>c.kind==='delete-paragraph' && c.mergeable).map(c=>[c.before,c]));
  const consumed=new Set<string>();
  for(const c of changes){
    if(c.kind!=='insert-paragraph')continue;
    const old=deleted.get(c.after),a=leftByText.get(c.after),b=rightByText.get(c.after);
    const destination=edits.get(c.id);
    if(!a || !b || !a.id || !old || destination?.kind!=='insert-paragraph'
      || rows[old.row]?.left?.id!==a.id || rows[c.row]?.right?.id!==b.id)continue;
    const content=(p:Block)=>JSON.stringify([p.styleId,p.directParagraphFormat,newRuns(p)]);
    if(content(a)!==content(b))continue;
    c.kind='move-paragraph';
    c.before=c.after;
    c.properties=[{name:'row',before:old.row+1,after:c.row+1}];
    edits.set(c.id,{kind:c.kind,paragraphId:a.id,expected:c.after,
      ...optionalField('beforeId', destination.beforeId),...optionalField('afterId',destination.afterId)});
    consumed.add(old.id);
    edits.delete(old.id);
  }
  function storyText(doc: Counterpart): Map<string, string> {
    const stories = new Map<string, string>();
    for (const [index, section] of records(doc.sections).entries()) for (const type of ['headers', 'footers']) {
      for (const story of records(section[type])) stories.set(type + ':' + index + ':' + string(story.type), blocks(story.blocks).map(blockText).join('\n'));
    }
    for (const type of ['footnotes', 'endnotes', 'comments'] as const) {
      for (const [index, item] of records(doc[type]).entries()) stories.set(type + ':' + index, string(item.text) || blocks(item.blocks).map(blockText).join('\n'));
    }
    let boxIndex=0;
    function collectBoxes(items:Block[]) {
      for (const block of items) {
        if(block.type==='table') for(const row of records(block.rows))
          for(const cell of records(row.cells)) collectBoxes(blocks(cell.blocks));
        for(const run of records(block.runs)) {
          const image=field(run.image);
          if(image.drawingKind==='text-box') stories.set('boxes:'+boxIndex++,
            records(field(image.box).paragraphs).map(p=>string(p.text)).join('\n'));
        }
      }
    }
    collectBoxes(blocks(doc.blocks));
    return stories;
  }
  const existing = storyText(original), proposed = storyText(revised);
  for (const key of new Set([...existing.keys(), ...proposed.keys()])) {
    const left = existing.get(key) ?? '', right = proposed.get(key) ?? '';
    if (left === right) continue;
    const row = rows.push({ left: { text: left }, right: { text: right }, kind: 'story' }) - 1;
    add(row, 'structure', left, right);
    const area=itemAt(key.split(':'), 0);
    itemAt(changes, changes.length - 1).areas=[area==='footnotes'||area==='endnotes'?'notes':area==='headers'||area==='footers'?'stories':area];
  }
  return { rows, changes:changes.filter(c=>!consumed.has(c.id)), edits };
}
