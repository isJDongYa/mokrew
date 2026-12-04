// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/ast/blockStructure.mjs
export function prepareDocxBlockMove(ast, command) {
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

  const changedNodeIds = Object.freeze(container.slice(firstIndex, lastIndex + 1).map(({ meta }) => meta.nodeId));
  return Object.freeze({
    ast,
    changed: true,
    changedNodeIds,
    structuralChanges: Object.freeze(changedNodeIds.map(nodeId => Object.freeze({ kind: 'move', nodeId }))),
    inverse: Object.freeze(inverseMove(container, firstIndex, lastIndex, requestedIds)
      ?? { kind: 'docx.internal.restore', commandKind: command.kind }),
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

function normalizedId(value) {
  if (typeof value !== 'string' || !value.trim()) {
    throw new TypeError('DOCX paragraph id must be non-empty text');
  }
  return value.trim().toLowerCase();
}
