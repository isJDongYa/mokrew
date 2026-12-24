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
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { markFieldRefresh } from './wordLinkedFieldNative.js';
import { findOoxmlElements, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { readWordDatabaseInstruction, scanWordDatabaseFields } from '../../wordDatabaseFields.js';
import { createRun, createTable } from './wordDocumentEditor.part06.js';
import { directWordChild, isWord, wordElement, wordName } from './wordDocumentEditor.part09.js';

export function writeWordDatabaseCache(context: WordAstContext, command: WordCommand<'word.writeDatabaseCache'>) {
  const group = scanWordDatabaseFields(context.body)[command.ordinal];
  const declaration = group && readWordDatabaseInstruction(group.instruction);
  if (!declaration || group.locked || group.instruction !== command.instruction) throw new Error('The DOCX DATABASE field changed before refreshing');
  const priorTable = group.table;
  if (priorTable && ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'sdt', 'drawing', 'object', 'fldChar']
    .some(name => findOoxmlElements(priorTable, context.wordNamespace, name).length)) {
    throw new Error('The old DOCX DATABASE result contains annotated or embedded material');
  }
  const values = command.rows;
  const first = values[0];
  if (!first?.length) throw new Error('Empty DOCX database table');
  const table = createTable(context, values.length, first.length);
  const originals = table.children.filter((node): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, 'tr'));
  for (const [rowIndex, row] of originals.entries()) {
    const cells = row.children.filter((node): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, 'tc'));
    if (rowIndex === 0 && declaration.header) {
      const header = wordElement(context, 'trPr', [], [wordElement(context, 'tblHeader')]);
      row.children.unshift(header);
    }
    for (const [columnIndex, cell] of cells.entries()) {
      const paragraph = directWordChild(cell, 'p');
      const text = values[rowIndex]?.[columnIndex];
      if (!paragraph || text === undefined) throw new Error('Invalid DOCX database cell');
      paragraph.children = [createRun(context, { text, ...(declaration.header && rowIndex === 0 ? { bold: true } : {}) })];
    }
  }
  const before = group.table ?? group.end;
  const index = context.body.children.indexOf(before);
  context.body.children.splice(index, group.table ? 1 : 0, table);
  markFieldRefresh(context,group.flag,command);
  setOoxmlAttribute(group.flag, wordName(context, 'dirty'), undefined);
}
