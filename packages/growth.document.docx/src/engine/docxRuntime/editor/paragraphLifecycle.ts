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
import { itemAt } from '@mokrew/contracts/field-values';
import type { WordDocumentEditCommand, WordSessionSnapshot, WordCommand } from '../wordTypes.js';
import { nextDocumentParagraphId } from './native/wordIdentifiers.js';
import { findParagraphLocation } from '../ast/documentTree.js';

export function prepareDocxParagraphLifecycleEdit(ast: WordSessionSnapshot, command: WordDocumentEditCommand) {
  // The native editor preserves the insertion order when body content follows the final section properties.
  const lastSection = ast.word.sections.at(-1);
  if (lastSection && lastSection.endBlockIndex < ast.word.blocks.length) return undefined;
  if (command.kind === 'word.insertParagraph') return insertParagraph(ast, command);
  if (command.kind === 'word.deleteParagraph') return deleteParagraph(ast, command);
  return undefined;
}

function insertParagraph(ast: WordSessionSnapshot, command: WordCommand<'word.insertParagraph'>) {
  if (command.position!==undefined && (!['before','after'].includes(command.position) || !command.afterParagraphId)) {
    throw new TypeError('DOCX paragraph position requires a paragraph anchor and before or after');
  }
  if (typeof command.text !== 'string') throw new TypeError('DOCX paragraph text must be a string');
  if (command.text.length > 5_000_000) throw new RangeError('DOCX paragraph text is too long');
  const id = command.paragraphId === undefined
    ? nextDocumentParagraphId()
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

function deleteParagraph(ast: WordSessionSnapshot, command: WordCommand<'word.deleteParagraph'>) {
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

function describeEdit<W extends WordDocumentEditCommand, I extends {kind:string}>(ast: WordSessionSnapshot, writeCommand: W, nodeId: string, kind: string, inverse: I) {
  return Object.freeze({
    ast,
    changed: true,
    writeCommand: Object.freeze(writeCommand),
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind, nodeId })]),
    inverse: Object.freeze(inverse),
  });
}

function isSimpleParagraph(paragraph: import('../ast/documentAst.js').DocxParagraph) {
  if (paragraph.runs.length !== 1) return false;
  const run = paragraph.runs[0];
  return !!run && !run.revision && !run.math && !run.noteReference && !run.storyReferenceMark
    && !run.noteSeparatorMark && !run.dynamicBlock && !run.lastRenderedPageBreak
    && !run.symbol && !run.ruby && !run.break && !run.hyphen && !run.positionalTab
    && Object.keys(run.directFormat ?? {}).length === 0;
}

function paragraphCount(blocks: WordSessionSnapshot['word']['blocks']) {
  let count = 0;
  for (const block of blocks) {
    if (block.type === 'paragraph') count += 1;
    else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) count += paragraphCount(cell.blocks);
    }
  }
  return count;
}

function validatedNewParagraphId(blocks: WordSessionSnapshot['word']['blocks'], value: string) {
  const match = /^word:para:([0-9a-f]{8})$/iu.exec(value);
  if (!match) throw new TypeError(`DOCX paragraph id is invalid: ${value}`);
  const normalized = itemAt(match, 1).toUpperCase();
  if (paragraphIds(blocks).has(normalized)) throw new Error(`DOCX paragraph id already exists: ${value}`);
  return `word:para:${normalized}`;
}

function paragraphIds(blocks: WordSessionSnapshot['word']['blocks'], result = new Set<string>()) {
  for (const block of blocks) {
    if (block.type === 'paragraph') result.add(block.id.slice('word:para:'.length).toUpperCase());
    else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) paragraphIds(cell.blocks, result);
    }
  }
  return result;
}
