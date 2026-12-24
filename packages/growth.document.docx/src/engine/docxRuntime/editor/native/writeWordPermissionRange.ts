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
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { insertCommentBoundary } from './wordDocumentEditor.part02.js';
import { validatedTextOffset, wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { requireParagraph } from './wordDocumentEditor.part04.js';
import { descendantElementsByLocalName, findParent, isWord, removeNode, wordAttribute, wordElement } from './wordDocumentEditor.part09.js';

export function writeWordPermissionRange(context: WordAstContext, command: WordCommand<'word.setEditableRange'>) {
  const all = (name: string) => descendantElementsByLocalName(context.root, name).filter(node => isWord(node, name));
  if (command.remove === true) {
    const id = typeof command.id === 'string' ? command.id : '';
    const pair = ['permStart', 'permEnd'].map(tag => all(tag).filter(node => getOoxmlAttribute(node, node.name.namespaceUri, 'id') === id));
    if (!id || pair.some(nodes => nodes.length !== 1)) throw new Error('允许编辑的区间已经变化，请重新选择');
    for (const nodes of pair) {
      const node = itemAt(nodes, 0);
      const parent = findParent(context.root, node);
      if (parent) removeNode(parent, node);
    }
    return;
  }
  const { start, end } = command.range ?? {};
  // The legacy unqualified command explicitly grants the selected span to
  // everyone. Never widen a named or malformed recipient to that default.
  const recipient = (key: 'editor'|'group') => {
    if (command[key] !== undefined && command.range?.[key] !== undefined && command[key] !== command.range[key])
      throw new Error('允许编辑的用户或组存在冲突');
    return command[key] === undefined ? command.range?.[key] : command[key];
  };
  const editor = recipient('editor'), group = recipient('group');
  if (['ed','edGrp','user','colFirst','colLast'].some(key => Object.hasOwn(command,key) || command.range && Object.hasOwn(command.range,key)))
    throw new Error('请使用 editor 或 group 指定允许编辑的正文区间');
  if (editor !== undefined && (group !== undefined || typeof editor !== 'string' || editor.trim() !== editor ||
      !editor || editor.length > 255 || /[\u0000-\u001f\ud800-\udfff]/u.test(editor)))
    throw new Error('允许编辑的用户无效或同时指定了用户组');
  if (group !== undefined && !['none','everyone','administrators','contributors','editors','owners','current'].includes(group))
    throw new Error('允许编辑的用户组无效');
  if (!start || !end) throw new Error('请先选择允许编辑的文本');
  const paragraphs = all('p');
  const startParagraph = requireParagraph(context, start.paragraphId);
  const endParagraph = requireParagraph(context, end.paragraphId);
  const startOrder = paragraphs.indexOf(startParagraph);
  const endOrder = paragraphs.indexOf(endParagraph);
  const from = validatedTextOffset(start.offset, wordVisibleTextLength(startParagraph), 'startOffset');
  const to = validatedTextOffset(end.offset, wordVisibleTextLength(endParagraph), 'endOffset');
  if (startOrder < 0 || endOrder < startOrder || endOrder === startOrder && to <= from) {
    throw new Error('请选择非空的正文区间');
  }
  const used = new Set([...all('permStart'), ...all('permEnd')].map(node => getOoxmlAttribute(node, node.name.namespaceUri, 'id')));
  let next = 1;
  while (used.has(String(next))) next++;
  const id = String(next);
  insertCommentBoundary(context, endParagraph, to, wordElement(context, 'permEnd', [wordAttribute(context, 'id', id)]));
  insertCommentBoundary(context, startParagraph, from, wordElement(context, 'permStart', [
    wordAttribute(context, 'id', id),
    editor === undefined ? wordAttribute(context, 'edGrp', group ?? 'everyone') : wordAttribute(context, 'ed', editor),
  ]));
}
