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
import { optionalField, isList as isArrayValue } from '@mokrew/contracts/field-values';
import type { WordCommand, WordDocumentEditCommand, WordSessionSnapshot } from '../wordTypes.js';
import { chapterMoves } from '@mokrew/docx-shared/chapter-move';
type Blocks = WordSessionSnapshot['word']['blocks'];
type Location = {container:Blocks; index:number};
export function prepareDocxBlockMove(ast: WordSessionSnapshot, command: WordDocumentEditCommand) {
  if (command.kind === 'word.moveChapter') return prepareChapterMove(ast, command);
  if (command.kind !== 'word.moveParagraphs') return undefined;
  const isList = isArrayValue(command.paragraphIds);
  if (!isList
    || command.paragraphIds.length === 0
    || command.paragraphIds.length > 10_000) {
    throw new TypeError('DOCX paragraph move must contain between 1 and 10,000 paragraphs');
  }
  if (!['before', 'after'].includes(command.position)) {
    throw new TypeError('DOCX paragraph move position must be before or after');
  }

  const requestedIds = command.paragraphIds.map(normalizedId);
  if (new Set(requestedIds).size !== requestedIds.length) {
    throw new TypeError('DOCX paragraph move contains a duplicate paragraph id');
  }
  const targetId = normalizedId(command.targetParagraphId);
  if (requestedIds.includes(targetId)) {
    throw new TypeError('DOCX paragraph move target must not be part of its source range');
  }

  const locations = paragraphLocations(ast.word.blocks);
  const sources = requestedIds.map((id) => requiredLocation(locations, id));
  const target = requiredLocation(locations, targetId);
  const container = target.container;
  if (sources.some((source) => source.container !== container) || target.container !== container) {
    throw new Error('DOCX paragraph move source and target must share one block container');
  }

  const sourceIndexes = sources.map(({ index }) => index).sort((left, right) => left - right);
  const firstIndex = sourceIndexes[0];
  const lastIndex = sourceIndexes.at(-1);
  if (firstIndex===undefined || lastIndex===undefined || lastIndex - firstIndex + 1 !== sourceIndexes.length) {
    throw new Error('DOCX paragraph move source paragraphs must be contiguous block siblings');
  }

  // A comment's reference may be in a third paragraph. Keep all of its
  // anchors together, including a range spanning multiple paragraphs.
  const moved = new Set(requestedIds);
  const insert = target.index + (command.position === 'after' ? 1 : 0);
  for (const marker of [...ast.word.bookmarks ?? [], ...ast.word.comments ?? []]) {
    const ids = [marker.startParagraphId, marker.endParagraphId, 'referenceParagraphId' in marker ? marker.referenceParagraphId : undefined]
      .filter(id=>id!==undefined).map(normalizedId);
    const [from, to] = ids.map(id => locations.get(id));
    if (ids.some(id => moved.has(id)) && !ids.every(id => moved.has(id))
      || from?.container === container && to?.container === container
        && from.index < firstIndex && lastIndex < to.index && (insert <= from.index || insert > to.index)) {
      throw new Error('Move all paragraphs in the DOCX bookmark or comment range together');
    }
  }

  const changedNodeIds = Object.freeze(container.slice(firstIndex, lastIndex + 1).map(block => {
    if (block.type!=='paragraph') throw new Error('Select contiguous paragraphs');
    return block.meta.nodeId;
  }));
  return Object.freeze({
    ast,
    changed: true,
    changedNodeIds,
    structuralChanges: Object.freeze(changedNodeIds.map(nodeId => Object.freeze({ kind: 'move', nodeId }))),
    inverse: Object.freeze(inverseMove(container, firstIndex, lastIndex, requestedIds)
      ?? { kind: 'docx.internal.restore', commandKind: command.kind }),
  });
}

function prepareChapterMove(ast: WordSessionSnapshot, command: WordCommand<'word.moveChapter'>) {
  const result = chapterMoves(ast.word).plan(normalizedId(command.sourceHeadingId),
    normalizedId(command.targetHeadingId), command.position);
  if ('error' in result) throw new Error(result.error);
  const { start, end, endBeforeId, insertBeforeId } = result;
  const { blocks } = ast.word;
  const changedNodeIds = blocks.slice(start, end).flatMap(block => 'meta' in block && block.meta.nodeId ? [block.meta.nodeId] : []);
  return Object.freeze({
    ast, changed: true, changedNodeIds: Object.freeze(changedNodeIds),
    writeCommand: Object.freeze({ ...command, ...result.command, kind:command.kind, ...optionalField('endBeforeId',endBeforeId), ...optionalField('insertBeforeId',insertBeforeId) }),
    structuralChanges: Object.freeze(changedNodeIds.map(nodeId => Object.freeze({ kind: 'move', nodeId }))),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
  });
}

function inverseMove(container: Blocks, firstIndex: number, lastIndex: number, paragraphIds: string[]) {
  const previous = container[firstIndex - 1];
  if (previous?.type === 'paragraph') return {
    kind: 'word.moveParagraphs', paragraphIds: [...paragraphIds],
    targetParagraphId: previous.id, position: 'after',
  };
  const next = container[lastIndex + 1];
  if (next?.type === 'paragraph') return {
    kind: 'word.moveParagraphs', paragraphIds: [...paragraphIds],
    targetParagraphId: next.id, position: 'before',
  };
  return undefined;
}

function paragraphLocations(blocks: Blocks, result = new Map<string,Location>()) {
  for (const [index, block] of blocks.entries()) {
    if (block.type === 'paragraph') result.set(normalizedId(block.id), { container: blocks, index });
    if (block.type !== 'table') continue;
    for (const row of block.rows) for (const cell of row.cells) paragraphLocations(cell.blocks, result);
  }
  return result;
}

function requiredLocation(locations: Map<string, Location>, id: string) {
  const location = locations.get(id);
  if (!location) throw new Error(`DOCX paragraph was not found: ${id}`);
  return location;
}

function normalizedId(value: string) {
  if (typeof value !== 'string' || !value.trim()) {
    throw new TypeError('DOCX paragraph id must be non-empty text');
  }
  return value.trim().toLowerCase();
}
