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
import type { WordDocumentEditCommand, WordSessionSnapshot, WordCommand } from '../wordTypes.js';
import { findParagraphLocation } from '../ast/documentTree.js';

const sectionStarts = new Set(['continuous', 'nextPage', 'oddPage', 'evenPage']);

export function prepareDocxBreakEdit(ast: WordSessionSnapshot, command: WordDocumentEditCommand) {
  if (command.kind === 'word.insertPageBreak') {
    // Standalone page-break paragraphs belong to the body. Resolve the anchor
    // in the current AST, never by treating the last cell as the table end.
    const { afterParagraphId, tableId, position } = command;
    if (position !== undefined && position !== 'before' && position !== 'after')
      throw new TypeError('Invalid DOCX page break position');
    if (afterParagraphId !== undefined && tableId !== undefined)
      throw new Error('Choose one DOCX page break anchor');
    const target = tableId === undefined ? afterParagraphId : tableId;
    if (target === undefined) {
      if (position !== undefined) throw new Error('A positioned page break requires an anchor');
      return; // The existing anchorless command appends at the document end.
    }
    const type = tableId === undefined ? 'paragraph' : 'table';
    const anchor = typeof target === 'string' && ast.word.blocks.find(block =>
      block.type === type && block.id.toLowerCase() === target.toLowerCase());
    if (!anchor || !("meta" in anchor)) throw new Error('Select a body paragraph or table for a DOCX page break');
    return describeEdit(ast, command, 'insert', anchor.meta.nodeId, [anchor.meta.nodeId]);
  }
  if (command.kind === 'word.insertHardBreak') return prepareHardBreak(ast, command);
  if (command.kind === 'word.deleteHardBreak') {
    const location = typeof command.paragraphId === 'string' && findParagraphLocation(ast.word.blocks, command.paragraphId);
    const run = location && location.paragraph.runs.find(item => item.hardBreakOrdinal === command.ordinal && item.break?.kind === command.breakType);
    if (!location || location.container !== ast.word.blocks || location.paragraph.parentContentControlId
      || !Number.isSafeInteger(command.ordinal) || !['page', 'column'].includes(command.breakType)
      || !run || run.field || run.revision || ast.word.trackChanges) {
      throw new Error('Select an editable DOCX page or column break');
    }
    const nodeId = location.paragraph.meta.nodeId;
    return describeEdit(ast, { ...command, paragraphId: location.paragraph.id }, 'remove', nodeId, [nodeId]);
  }
  if (command.kind !== 'word.insertSectionBreak' && command.kind !== 'word.deleteSectionBreak') return;
  const { sections, blocks } = ast.word;
  if (command.kind === 'word.deleteSectionBreak') {
    const index = sections.findIndex(section => section.id.toLowerCase() === command.sectionId?.toLowerCase());
    const selected = sections[index];
    if (!selected || index >= sections.length - 1) throw new Error('Select a removable DOCX section break');
    return describeEdit(ast, command, 'remove', selected.meta.nodeId,
      sections.slice(index).map(section => section.meta.nodeId));
  }

  if (command.blankOrientation !== undefined && (!['landscape','portrait'].includes(command.blankOrientation) ||
      command.sectionStart !== 'nextPage' || ast.word.trackChanges)) throw new Error('Cannot insert an oriented page here');
  if (!sectionStarts.has(command.sectionStart)) throw new TypeError('Invalid DOCX section start');
  const paragraphId = command.paragraphId ?? command.afterParagraphId;
  const paragraphIndex = blocks.findIndex(block => block.type === 'paragraph' && block.id.toLowerCase() === paragraphId?.toLowerCase());
  if (paragraphIndex < 0) throw new Error('DOCX section breaks require a body paragraph');
  const index = sections.findIndex(section => paragraphIndex >= section.startBlockIndex && paragraphIndex < section.endBlockIndex);
  const section = sections[index];
  const paragraph = blocks[paragraphIndex];
  if (paragraph?.type!=='paragraph') throw new Error('DOCX section breaks require a body paragraph');
  const { offset } = command;
  if (offset !== undefined && (!Number.isSafeInteger(offset) || offset < 0 || offset > paragraph.text.length)) {
    throw new RangeError('DOCX section break offset is outside the paragraph');
  }
  if (!section || index < sections.length - 1 && paragraphIndex + 1 === section.endBlockIndex
    && (offset === undefined || offset === paragraph.text.length)) {
    throw new Error('This paragraph already ends a DOCX section');
  }
  const nodeId = section.meta.nodeId;
  if (offset !== undefined) {
    return describeEdit(ast, { ...command, paragraphId: paragraph.id,
      ...(command.blankOrientation ? {atDocumentEnd:paragraphIndex===blocks.length-1 && offset===paragraph.text.length} : {}) }, 'insert', nodeId, [paragraph.meta.nodeId, nodeId]);
  }
  return describeEdit(ast, command, 'insert', nodeId,
    [...sections.slice(index).map(item => item.meta.nodeId), 'docx:word:section:' + sections.length],
    { kind: 'word.deleteSectionBreak', sectionId: section.id });
}

function prepareHardBreak(ast: WordSessionSnapshot, command: WordCommand<'word.insertHardBreak'>) {
  const location = typeof command.paragraphId === 'string' ? findParagraphLocation(ast.word.blocks, command.paragraphId) : undefined;
  if (!location || location.container !== ast.word.blocks) throw new Error('DOCX page and column breaks require a body paragraph');
  const { paragraph, index } = location;
  const { offset } = command;
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > paragraph.text.length) {
    throw new RangeError('DOCX break offset is outside the paragraph');
  }
  const breakType = command.breakType === 'blank' ? 'page' : command.breakType;
  if (breakType !== 'page' && breakType !== 'column') throw new TypeError('Invalid DOCX hard break');
  const count = command.breakType === 'blank' && (index < ast.word.blocks.length - 1 || offset < paragraph.text.length) ? 2 : 1;
  let position = 0;
  for (const run of paragraph.runs) {
    const end = position + run.text.length;
    if (offset < end) {
      if (offset > position && (run.field || run.math || run.drawing || run.ruby || run.revision)) {
        throw new Error('The break cannot split a protected DOCX inline object');
      }
      break;
    }
    position = end;
  }
  const nodeId = paragraph.meta.nodeId;
  return describeEdit(ast, { ...command, paragraphId: paragraph.id, breakType, count }, 'insert', nodeId, [nodeId]);
}

function describeEdit(ast: WordSessionSnapshot, writeCommand: WordCommand<'word.insertPageBreak'|'word.insertHardBreak'|'word.deleteHardBreak'|'word.insertSectionBreak'|'word.deleteSectionBreak'>, kind: string, nodeId: string, changedNodeIds: string[], inverse?:WordCommand<'word.insertSectionBreak'|'word.deleteSectionBreak'>) {
  const offset = 'offset' in writeCommand ? writeCommand.offset : undefined;
  return Object.freeze({
    ast,
    changed: true,
    writeCommand: Object.freeze(writeCommand),
    changedNodeIds: Object.freeze(changedNodeIds),
    structuralChanges: Object.freeze([Object.freeze({ kind, nodeId, ...(offset === undefined ? {} : { offset }) })]),
    inverse: Object.freeze(inverse ?? { kind: 'docx.internal.restore', commandKind: writeCommand.kind }),
  });
}
