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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { requireParagraph } from './wordDocumentEditor.part04.js';
import { createParagraph } from './wordDocumentEditor.part05.js';
import { insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import { directWordChild, ensureWordChild, isWord, removeNode, findParent, visit } from './wordDocumentEditor.part09.js';

export function moveWordChapter(context: WordAstContext, command: WordCommand<'word.moveChapter'>) {
  const body = context.body;
  const at = (id: string) => {
    const node = requireParagraph(context, id);
    if (findParent(context.root, node) !== body) throw new Error('DOCX chapter headings must belong to the body');
    return node;
  };
  const source = at(command.sourceHeadingId), target = at(command.targetHeadingId);
  const blocks = childOoxmlElements(body);
  const start = blocks.indexOf(source), next = blocks.indexOf(target);
  const sectionMark = (node: OoxmlXmlElement | undefined) => node && isWord(node, 'p') && directWordChild(
    directWordChild(node, 'pPr') ?? node, 'sectPr');
  const first = blocks.slice(0, start).findLastIndex(sectionMark) + 1;
  const end = blocks.findIndex((block, index) => index >= start && (sectionMark(block) || isWord(block, 'sectPr')));
  const inlineSection = end >= 0 && sectionMark(blocks[end]);
  const limit = end < 0 ? blocks.length : end + Number(Boolean(inlineSection));
  const stop = command.endBeforeId ? blocks.indexOf(at(command.endBeforeId)) : limit;
  const insert = command.insertBeforeId ? blocks.indexOf(at(command.insertBeforeId)) : limit;
  if (next < first || next >= limit || stop <= start || stop > limit || insert < first || insert > limit
    || insert >= start && insert <= stop) throw new Error('A DOCX chapter move must stay within its section');
  let fields = 0;
  for (const block of blocks.slice(start, stop)) visit(block, element => {
    if (!isWord(element, 'fldChar')) return;
    const type = getOoxmlAttribute(element, context.wordNamespace, 'fldCharType');
    if (type === 'begin') fields++;
    else if (type === 'end') fields--;
    if (fields < 0 || type === 'separate' && fields === 0) throw new Error('The chapter crosses a DOCX field boundary');
  });
  if (fields !== 0) throw new Error('The chapter crosses a DOCX field boundary');
  const nextSection = blocks[limit];
  const rawIndex = (index: number) => blocks[index] ? body.children.indexOf(blocks[index]) : body.children.length;
  const startIndex = rawIndex(start), stopIndex = rawIndex(stop);
  const destination = blocks[insert];
  if (inlineSection && (stop === limit || insert === limit)) {
    const properties = directWordChild(itemAt(blocks, end), 'pPr');
    if (properties) removeNode(properties, inlineSection);
  }
  const chapter = body.children.splice(startIndex, stopIndex - startIndex);
  body.children.splice(destination ? body.children.indexOf(destination) : body.children.length, 0, ...chapter);
  if (inlineSection && (stop === limit || insert === limit)) {
    const boundary = nextSection ? body.children.indexOf(nextSection) : body.children.length;
    let closing = body.children.slice(0, boundary).findLast(node => node.kind === 'element');
    if (!closing || !isWord(closing, 'p')) {
      closing = createParagraph(context, []);
      body.children.splice(boundary, 0, closing);
    }
    insertWordPropertyChild(context, ensureWordChild(context, closing, 'pPr', 0), inlineSection);
  }
}
