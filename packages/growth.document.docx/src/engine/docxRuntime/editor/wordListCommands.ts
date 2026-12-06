// @ts-nocheck
import { findParagraphLocation } from '../ast/documentTree.js';

export function applyWordListCommand(ast, command) {
  const { action, startParagraphId, endParagraphId = startParagraphId } = command;
  if (!['set', 'level', 'continue', 'restart'].includes(action)) throw new TypeError('Unknown DOCX list action');
  if (typeof startParagraphId !== 'string' || typeof endParagraphId !== 'string') throw new TypeError('DOCX list edits require paragraph endpoints');
  if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing a DOCX list');
  const first = findParagraphLocation(ast.word.blocks, startParagraphId);
  const last = findParagraphLocation(ast.word.blocks, endParagraphId);
  if (!first || !last || first.container !== last.container) throw new Error('Select paragraphs in the same DOCX body or table cell');
  const blocks = first.container;
  const index = Math.min(first.index, last.index);
  const end = Math.max(first.index, last.index);
  const selection = blocks.slice(index, end + 1);
  if (selection.some(block => block.type !== 'paragraph')) throw new Error('Select a range consisting of DOCX paragraphs');
  const instances = new Map((ast.word.numbering?.instances ?? []).map(instance => [instance.id, instance]));
  const hasLevel = (id, level) => instances.get(id)?.levels.some(item => item.index === level);
  const firstParagraph = selection[0];
  const source = firstParagraph.numberingId;
  const level = firstParagraph.numberingLevel ?? 0;
  let edits;
  let create;
  if (action === 'set') {
    if (!['bullet', 'number', 'none'].includes(command.listType)) throw new TypeError('Unknown DOCX list type');
    if (command.listType === 'none') {
      edits = selection.filter(block => block.numberingId).map(block => edit(block, '0'));
    } else if (source && selection.every(block => block.numberingId === source && block.listType === command.listType)) {
      edits = [];
    } else {
      create = { listType: command.listType };
      edits = selection.map(block => edit(block, undefined, block.listType === command.listType ? block.numberingLevel : 0));
    }
  } else if (action === 'level') {
    if (command.delta !== -1 && command.delta !== 1) throw new TypeError('DOCX list levels can move by one level');
    edits = selection.flatMap(block => {
      const nextLevel = (block.numberingLevel ?? 0) + command.delta;
      return block.numberingId && hasLevel(block.numberingId, nextLevel) ? [edit(block, block.numberingId, nextLevel)] : [];
    });
  } else {
    if (firstParagraph.listType !== 'number' || !source
        || selection.some(block => block.numberingId !== source || (block.numberingLevel ?? 0) < level)) {
      throw new Error('Select a single DOCX numbered list sequence');
    }
    const sequence = [...selection];
    for (let position = end + 1; position < blocks.length; position += 1) {
      const block = blocks[position];
      if (block.type !== 'paragraph' || block.numberingId !== source || (block.numberingLevel ?? 0) < level) break;
      sequence.push(block);
    }
    if (action === 'restart') {
      if (!Number.isSafeInteger(command.start) || command.start < 0 || command.start > 2_147_483_647) {
        throw new TypeError('DOCX numbering start must be an integer between 0 and 2147483647');
      }
      create = { source, level, start: command.start };
      edits = sequence.map(block => edit(block));
    } else {
      const previous = blocks.slice(0, index).findLast(block => block.type === 'paragraph' && block.listType === 'number'
        && sequence.every(item => hasLevel(block.numberingId, item.numberingLevel ?? 0)));
      edits = previous && previous.numberingId !== source ? sequence.map(block => edit(block, previous.numberingId)) : [];
    }
  }
  if (!edits.length) return { ast, changed: false, skipWrite: true, changedNodeIds: [], structuralChanges: [] };
  const changedNodeIds = Object.freeze(edits.map(({ nodeId }) => nodeId));
  return Object.freeze({ ast, changed: true, reparseAfterWrite: true, changedNodeIds,
    structuralChanges: Object.freeze(changedNodeIds.map(nodeId => Object.freeze({ kind: 'replace', nodeId }))),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
    writeCommand: { kind: 'word.applyListEdits', edits, create },
  });
}

function edit(block, numberingId, level = block.numberingLevel ?? 0) {
  return { paragraphId: block.id, nodeId: block.meta.nodeId, numberingId, level };
}
