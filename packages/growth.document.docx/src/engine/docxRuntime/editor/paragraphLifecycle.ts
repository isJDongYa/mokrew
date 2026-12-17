// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/ast/paragraphLifecycle.mjs
import { findParagraphLocation } from '../ast/documentTree.js';

export function prepareDocxParagraphLifecycleEdit(ast, command) {
  // The native editor preserves the insertion order when body content follows the final section properties.
  const lastSection = ast.word.sections.at(-1);
  if (lastSection && lastSection.endBlockIndex < ast.word.blocks.length) return undefined;
  if (command.kind === 'word.insertParagraph') return insertParagraph(ast, command);
  if (command.kind === 'word.deleteParagraph') return deleteParagraph(ast, command);
  return undefined;
}

function insertParagraph(ast, command) {
  if (command.position!==undefined && (!['before','after'].includes(command.position) || !command.afterParagraphId)) {
    throw new TypeError('DOCX paragraph position requires a paragraph anchor and before or after');
  }
  if (typeof command.text !== 'string') throw new TypeError('DOCX paragraph text must be a string');
  if (command.text.length > 5_000_000) throw new RangeError('DOCX paragraph text is too long');
  const id = command.paragraphId === undefined
    ? nextParagraphId(ast.word.blocks)
    : validatedNewParagraphId(ast.word.blocks, command.paragraphId);
  const location = command.afterParagraphId === undefined
    ? undefined
    : findParagraphLocation(ast.word.blocks, command.afterParagraphId);
  if (command.afterParagraphId !== undefined && !location) {
    throw new Error(`DOCX paragraph was not found: ${command.afterParagraphId}`);
  }
  return describeEdit(ast, {
    ...command,
    ...(location ? { afterParagraphId: location.paragraph.id } : {}),
    paragraphId: id,
  }, `docx:${id}`, 'insert', { kind: 'word.deleteParagraph', paragraphId: id });
}

function deleteParagraph(ast, command) {
  const location = findParagraphLocation(ast.word.blocks, command.paragraphId);
  if (!location) throw new Error(`DOCX paragraph was not found: ${command.paragraphId}`);
  if (paragraphCount(ast.word.blocks) <= 1) throw new Error('A DOCX document must retain at least one paragraph');
  if (!isSimpleParagraph(location.paragraph)) return undefined;
  // A paragraph ending a section must be restored from the original AST.
  if (location.container === ast.word.blocks
    && ast.word.sections.slice(0, -1).some(section => section.endBlockIndex === location.index + 1)) return undefined;
  const previous = location.container[location.index - 1];
  if (previous && previous.type !== 'paragraph') return undefined;
  if (!previous && location.container !== ast.word.blocks) return undefined;

  const paragraph = location.paragraph;
  const inverse = {
    kind: 'word.insertParagraph',
    ...(previous ? { afterParagraphId: previous.id } : {}),
    text: paragraph.text,
    ...(paragraph.styleId ? { styleId: paragraph.styleId } : {}),
    paragraphId: paragraph.id,
  };
  return describeEdit(ast, { ...command, paragraphId: paragraph.id }, paragraph.meta.nodeId, 'remove', inverse);
}

function describeEdit(ast, writeCommand, nodeId, kind, inverse) {
  return Object.freeze({
    ast,
    changed: true,
    writeCommand: Object.freeze(writeCommand),
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind, nodeId })]),
    inverse: Object.freeze(inverse),
  });
}

function isSimpleParagraph(paragraph) {
  if (paragraph.runs.length !== 1) return false;
  const run = paragraph.runs[0];
  return !run.revision && !run.math && !run.noteReference && !run.storyReferenceMark
    && !run.noteSeparatorMark && !run.dynamicBlock && !run.lastRenderedPageBreak
    && !run.symbol && !run.ruby && !run.break && !run.hyphen && !run.positionalTab
    && Object.keys(run.directFormat ?? {}).length === 0;
}

function paragraphCount(blocks) {
  let count = 0;
  for (const block of blocks) {
    if (block.type === 'paragraph') count += 1;
    else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) count += paragraphCount(cell.blocks);
    }
  }
  return count;
}

function nextParagraphId(blocks) {
  const used = paragraphIds(blocks);
  for (let value = 0xE1000000; value <= 0xFFFFFFFF; value += 1) {
    const candidate = value.toString(16).toUpperCase().padStart(8, '0');
    if (!used.has(candidate)) return `word:para:${candidate}`;
  }
  throw new Error('DOCX paragraph identifier space is exhausted');
}

function validatedNewParagraphId(blocks, value) {
  const match = /^word:para:([0-9a-f]{8})$/iu.exec(value);
  if (!match) throw new TypeError(`DOCX paragraph id is invalid: ${value}`);
  const normalized = match[1].toUpperCase();
  if (paragraphIds(blocks).has(normalized)) throw new Error(`DOCX paragraph id already exists: ${value}`);
  return `word:para:${normalized}`;
}

function paragraphIds(blocks, result = new Set()) {
  for (const block of blocks) {
    if (block.type === 'paragraph') result.add(block.id.slice('word:para:'.length).toUpperCase());
    else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) paragraphIds(cell.blocks, result);
    }
  }
  return result;
}
