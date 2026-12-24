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
import { isList, isObject, object } from '@mokrew/contracts/field-values';
type Fields = Record<string, unknown>;
const records = (value: unknown): Fields[] => isList(value) ? value.filter(isObject) : [];
const text = (value: unknown): string => typeof value === 'string' ? value : '';

export function inspectWordDocument(snapshot: unknown) {
  const word = object(object(snapshot).word);
  const comments = records(word.comments).map((item) => ({
    id: text(item.id), author: text(item.author), text: text(item.text),
    date: text(item.date), resolved: item.resolved === true, parentId: text(item.replyToCommentId),
    startParagraphId: text(item.startParagraphId),
  }));
  const revisions = records(word.revisions).map((item) => ({
    id: text(item.id), type: text(item.type), author: text(item.author), date: text(item.date),
    text: text(item.text), paragraphId: text(item.paragraphId),
  }));
  const objects = new Map<string, { id: string; label: string; part: string; kind: string }>();
  function visit(blocks: Fields[]): void {
    for (const block of blocks) {
      if (block.compatibilityMode === 'vml' || block.drawingKind === 'embedded-object') {
        const id = text(block.drawingId);
        if (id) objects.set(id, { id, label: text(block.name) || text(block.programId) || id,
          part: text(block.partPath), kind: text(block.drawingKind) || 'legacy-vml' });
      }
      if (block.type === 'table') {
        for (const row of records(block.rows)) for (const cell of records(row.cells)) visit(records(cell.blocks));
      }
    }
  }
  visit(records(word.blocks));
  const printFieldsByParagraph = new Map<string, Array<{
    id: string; partPath: string; instruction: string; rectangles: string[]; startOrder: number;
  }>>();
  for (const field of records(word.fields)) {
    const directive = object(field.directive);
    if (directive.kind !== 'print') continue;
    const partPath = text(field.sourcePartPath);
    const key = partPath + '\u0000' + text(field.paragraphId);
    const group = printFieldsByParagraph.get(key) ?? [];
    group.push({
      id: text(field.id), partPath, instruction: text(field.code) || text(directive.rawInstruction),
      rectangles: records(directive.operands).filter(item => item.kind === 'postscript').map(item => text(item.rectangle)),
      startOrder: typeof field.sourceStartOrder === 'number' ? field.sourceStartOrder : 0,
    });
    printFieldsByParagraph.set(key, group);
  }
  const printFields = Array.from(printFieldsByParagraph.values()).flatMap(group => group.sort((left, right) => left.startOrder - right.startOrder))
    .map(({ id, partPath, instruction, rectangles }) => ({ id, partPath, instruction, rectangles }));
  const people = object(word.people);
  const authorCounts = new Map<string, { comments: number; changes: number }>();
  function count(rows: { author: string }[], kind: 'comments' | 'changes'): void {
    for (const { author } of rows) {
      const existing = authorCounts.get(author) ?? { comments: 0, changes: 0 };
      existing[kind]++;
      authorCounts.set(author, existing);
    }
  }
  count(comments, 'comments');
  count(revisions, 'changes');
  const reviewers = records(people.records).map(record => ({
    ...record, ...authorCounts.get(text(record.author)) ?? { comments: 0, changes: 0 },
  }));
  return { comments, revisions, legacyObjects: Array.from(objects.values()), ...(printFields.length ? { printFields } : {}), ...(people.partPath ? {
    people: { partPath: text(people.partPath), reviewers },
  } : {}) };
}
