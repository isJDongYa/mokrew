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
import { isList, object as record } from './fields.js';
type Fields = Record<string, unknown>;

export type WordRevisionPoint = { paragraphId: string; offset: number };
export type WordRevisionRange = { start: WordRevisionPoint; end: WordRevisionPoint };
export type WordRevisionScope = { author: string } | { range: WordRevisionRange };

const records = (value: unknown): Fields[] => isList(value) ? value.map(record) : [];
const string = (value: unknown): string => typeof value === 'string' ? value : '';

export function wordRevisionMembers(revision: Fields): Fields[] {
  return isList(revision.moveMembers) ? records(revision.moveMembers) : [revision];
}

export function wordRevisionAuthors(revisions: Fields[]): string[] {
  return [...new Set(revisions.flatMap(wordRevisionMembers).map(revision => string(revision.author)))];
}

export function wordLogicalRevisions(revisions: Fields[]): Fields[] {
  return revisions.filter(revision => !(revision.type === 'move-to' && revision.pairedRevisionId));
}

export function wordRevisionForMember(revisions: Fields[], memberId: string): Fields | undefined {
  return revisions.find(revision => revision.id === memberId || wordRevisionMembers(revision).some(member => member.id === memberId));
}

function revisionSpans(blocks: Fields[]) {
  const paragraphs = new Map<string, { start: number; length: number }>();
  const spans = new Map<string, { start: number; end: number }[]>();
  let offset = 0;

  function add(marker: Fields, start: number, end: number): void {
    const id = string(marker.id);
    if (!id || start >= end) return;
    const values = spans.get(id);
    if (values) values.push({ start, end });
    else spans.set(id, [{ start, end }]);
  }

  function visit(node: Fields): void {
    const start = offset;
    if (node.type === 'paragraph') {
      const length = string(node.text).length;
      // One position belongs to the paragraph break even when the paragraph is empty.
      paragraphs.set(string(node.id), { start, length });
      let runStart = start;
      for (const run of records(node.runs)) {
        const runEnd = runStart + string(run.text).length;
        for (const marker of [record(run.revision), ...records(run.reviewMarkers), ...records(run.reviewContainers)]) {
          add(marker, runStart, runEnd);
        }
        runStart = runEnd;
      }
      offset = start + length + 1;
    } else {
      for (const child of [...records(node.rows), ...records(node.cells), ...records(node.blocks)]) visit(child);
    }
    for (const mark of records(node.reviewMarkers)) {
      const point = ['paragraph-insert', 'paragraph-delete', 'move-from', 'move-to'].includes(string(mark.type));
      add(mark, point && node.type === 'paragraph' ? offset - 1 : start, offset);
    }
    for (const mark of records(node.reviewContainers)) add(mark, start, offset);
  }

  blocks.forEach(visit);
  return { paragraphs, spans };
}

/** The UI and the native session use the same source-order, half-open selection. */
export function wordRevisionsInScope(word: Fields, scope: WordRevisionScope): string[] {
  const revisions = records(word.revisions);
  const logical = wordLogicalRevisions(revisions);
  const byId = new Map(revisions.map(revision => [string(revision.id), revision]));
  const memberIds = (revision: Fields) => [revision, byId.get(string(revision.pairedRevisionId)) ?? {}]
    .flatMap(wordRevisionMembers);
  if ('author' in scope) {
    return logical.filter(revision => memberIds(revision).some(member => string(member.author) === scope.author))
      .map(revision => string(revision.id));
  }
  const { paragraphs, spans } = revisionSpans(records(word.blocks));
  const position = (point: WordRevisionPoint): number => {
    const paragraph = paragraphs.get(point?.paragraphId);
    if (!paragraph || !Number.isSafeInteger(point.offset) || point.offset < 0 || point.offset > paragraph.length) {
      throw new RangeError('DOCX revision selection does not identify a source paragraph position');
    }
    return paragraph.start + point.offset;
  };
  const first = position(scope.range.start), last = position(scope.range.end);
  if (first === last) return [];
  const start = Math.min(first, last), end = Math.max(first, last);
  return logical.filter(revision => memberIds(revision).some(member =>
    spans.get(string(member.id))?.some(span => span.start < end && start < span.end))).map(revision => string(revision.id));
}
