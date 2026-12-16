// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/ast/blockStructure.mjs
export function prepareDocxBlockMove(ast, command) {
  if (command.kind === 'word.moveChapter') return prepareChapterMove(ast, command);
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

  // A comment's reference may be in a third paragraph. Keep all of its
  // anchors together, including a range spanning multiple paragraphs.
  const moved = new Set(requestedIds);
  const insert = target.index + (command.position === 'after' ? 1 : 0);
  for (const marker of [...ast.word.bookmarks ?? [], ...ast.word.comments ?? []]) {
    const ids = [marker.startParagraphId, marker.endParagraphId, marker.referenceParagraphId]
      .filter(Boolean).map(normalizedId);
    const [from, to] = ids.map(id => locations.get(id));
    if (ids.some(id => moved.has(id)) && !ids.every(id => moved.has(id))
      || from?.container === container && to?.container === container
        && from.index < firstIndex && lastIndex < to.index && (insert <= from.index || insert > to.index)) {
      throw new Error('Move all paragraphs in the DOCX bookmark or comment range together');
    }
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

function prepareChapterMove(ast, command) {
  const { blocks, sections, bookmarks, comments, settings, trackChanges } = ast.word;
  if (trackChanges || settings?.documentProtection?.enforcement || !['before', 'after'].includes(command.position)) {
    throw new Error('Choose an editable DOCX chapter and a location in the same section');
  }
  const heading = id => blocks.findIndex(block => block.type === 'paragraph' && block.id.toLowerCase() === normalizedId(id));
  const start = heading(command.sourceHeadingId), target = heading(command.targetHeadingId);
  const source = blocks[start], destination = blocks[target];
  const level = source?.outlineLevel;
  const section = sections.find(item => start >= item.startBlockIndex && start < item.endBlockIndex);
  if (!section || typeof level !== 'number' || destination?.outlineLevel !== level || start === target
    || source.parentContentControlId || destination.parentContentControlId
    || target < section.startBlockIndex || target >= section.endBlockIndex) {
    throw new Error('Move a DOCX chapter next to a heading of the same level in its section');
  }
  const endOf = index => {
    const next = blocks.findIndex((block, position) => position > index && position < section.endBlockIndex
      && typeof block.outlineLevel === 'number' && block.outlineLevel <= level);
    return next < 0 ? section.endBlockIndex : next;
  };
  const end = endOf(start);
  const insert = command.position === 'before' ? target : endOf(target);
  if (insert >= start && insert <= end) throw new Error('The DOCX chapter is already at the requested position');
  const locations = new Map();
  function indexBlock(block, index) {
    if (block.type === 'paragraph') locations.set(block.id, index);
    if (block.type === 'table') for (const row of block.rows) for (const cell of row.cells) {
      for (const child of cell.blocks) indexBlock(child, index);
    }
  }
  blocks.forEach(indexBlock);
  for (const marker of [...bookmarks ?? [], ...comments ?? []]) {
    const from = locations.get(marker.startParagraphId), to = locations.get(marker.endParagraphId);
    const includes = index => index >= start && index < end;
    if (includes(from) !== includes(to)
      || from < start && end <= to && (insert <= from || insert > to)) {
      throw new Error('The selected chapter would split a DOCX bookmark or comment range');
    }
  }
  const changedNodeIds = blocks.slice(start, end).filter(block => !block.inParagraph && block.meta?.nodeId).map(block => block.meta.nodeId);
  return Object.freeze({
    ast, changed: true, changedNodeIds: Object.freeze(changedNodeIds),
    writeCommand: Object.freeze({ ...command, sourceHeadingId: source.id, targetHeadingId: destination.id,
      endBeforeId: end < section.endBlockIndex ? blocks[end].id : undefined,
      insertBeforeId: insert < section.endBlockIndex ? blocks[insert].id : undefined }),
    structuralChanges: Object.freeze(changedNodeIds.map(nodeId => Object.freeze({ kind: 'move', nodeId }))),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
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
