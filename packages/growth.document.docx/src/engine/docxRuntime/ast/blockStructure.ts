// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/ast/blockStructure.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { stripBlockMetadata } from './documentTree.js';

export function applyDocxBlockStructureCommand(ast, command) {
  if (command.kind !== 'word.moveParagraphs') return undefined;
  if (!Array.isArray(command.paragraphIds)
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
  const container = sources[0].container;
  if (sources.some((source) => source.container !== container) || target.container !== container) {
    throw new Error('DOCX paragraph move source and target must share one block container');
  }

  const sourceIndexes = sources.map(({ index }) => index).sort((left, right) => left - right);
  const firstIndex = sourceIndexes[0];
  const lastIndex = sourceIndexes.at(-1);
  if (lastIndex - firstIndex + 1 !== sourceIndexes.length) {
    throw new Error('DOCX paragraph move source paragraphs must be contiguous block siblings');
  }

  const inverse = inverseMove(container, firstIndex, lastIndex, requestedIds);
  if (!inverse) return undefined;
  const sourceIds = new Set(requestedIds);
  const moved = container
    .slice(firstIndex, lastIndex + 1)
    .map((paragraph) => Object.freeze({ ...paragraph, meta: dirtyMeta(paragraph.meta) }));
  const remaining = container.filter((block) => !sourceIds.has(normalizedBlockId(block)));
  const targetIndex = remaining.findIndex((block) => normalizedBlockId(block) === targetId);
  const insertionIndex = targetIndex + (command.position === 'after' ? 1 : 0);
  const reordered = Object.freeze([
    ...remaining.slice(0, insertionIndex), ...moved, ...remaining.slice(insertionIndex),
  ]);
  if (container.every((block, index) => block === reordered[index])) return noChange(ast);

  const blocks = replaceContainer(ast.word.blocks, container, reordered);
  const changedNodeIds = Object.freeze(moved.map(({ meta }) => meta.nodeId));
  const rootMeta = dirtyMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      word: Object.freeze({ ...ast.word, blocks }),
      projectionWord: Object.freeze({
        ...ast.projectionWord,
        blocks: stripBlockMetadata(blocks),
      }),
      blockStructureEdits: Object.freeze([...ast.blockStructureEdits, Object.freeze({
        kind: command.kind,
        paragraphIds: Object.freeze([...command.paragraphIds]),
        targetParagraphId: command.targetParagraphId,
        position: command.position,
      })]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    }),
    changed: true,
    changedNodeIds,
    structuralChanges: Object.freeze(changedNodeIds.map((nodeId) => Object.freeze({
      kind: 'move', nodeId,
    }))),
    inverse: Object.freeze(inverse),
  });
}

function inverseMove(container, firstIndex, lastIndex, paragraphIds) {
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

function paragraphLocations(blocks, result = new Map()) {
  for (const [index, block] of blocks.entries()) {
    if (block.type === 'paragraph') result.set(normalizedId(block.id), { container: blocks, index });
    if (block.type !== 'table') continue;
    for (const row of block.rows) for (const cell of row.cells) paragraphLocations(cell.blocks, result);
  }
  return result;
}

function requiredLocation(locations, id) {
  const location = locations.get(id);
  if (!location) throw new Error(`DOCX paragraph was not found: ${id}`);
  return location;
}

function replaceContainer(blocks, target, replacement) {
  if (blocks === target) return replacement;
  let changed = false;
  const next = blocks.map((block) => {
    if (block.type !== 'table') return block;
    let tableChanged = false;
    const rows = block.rows.map((row) => {
      let rowChanged = false;
      const cells = row.cells.map((cell) => {
        const nested = replaceContainer(cell.blocks, target, replacement);
        if (nested === cell.blocks) return cell;
        rowChanged = true;
        return Object.freeze({ ...cell, blocks: nested });
      });
      if (!rowChanged) return row;
      tableChanged = true;
      return Object.freeze({ ...row, cells: Object.freeze(cells) });
    });
    if (!tableChanged) return block;
    changed = true;
    return Object.freeze({ ...block, rows: Object.freeze(rows) });
  });
  return changed ? Object.freeze(next) : blocks;
}

function normalizedId(value) {
  if (typeof value !== 'string' || !value.trim()) {
    throw new TypeError('DOCX paragraph id must be non-empty text');
  }
  return value.trim().toLowerCase();
}

function normalizedBlockId(block) {
  return typeof block.id === 'string' ? block.id.toLowerCase() : '';
}

function dirtyMeta(meta) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}
