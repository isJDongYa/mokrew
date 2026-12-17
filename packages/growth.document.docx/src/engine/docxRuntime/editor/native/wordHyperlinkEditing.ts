// @ts-nocheck
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { createEditableRunNode } from './wordDocumentEditor.part05.js';
import { validatedWordHyperlink } from './wordDocumentEditor.part06.js';
import { isWord, partRelationshipById, removePartRelationship, visit, wordName, wordRelationshipNamespace } from './wordDocumentEditor.part09.js';

export function writeWordHyperlink(context, paragraph, command) {
  if (!Number.isSafeInteger(command.offset) || command.offset < 0 || typeof command.expectedHref !== 'string') {
    throw new TypeError('A Word hyperlink must identify its source text and original address');
  }
  let position = 0;
  const hyperlink = childOoxmlElements(paragraph).find(node => {
    const start = position;
    position += wordVisibleTextLength(node);
    return isWord(node, 'hyperlink') && start <= command.offset && command.offset < position;
  });
  const relationship = wordRelationshipNamespace(context);
  const existingId = getOoxmlAttribute(hyperlink, relationship, 'id');
  const anchor = getOoxmlAttribute(hyperlink, context.wordNamespace, 'anchor');
  const existing = existingId && partRelationshipById(context.entries, context.partPath, existingId, true, context.partChanges);
  const current = existing?.targetMode === 'External' ? existing.target : anchor && '#' + anchor;
  if (!hyperlink || current !== command.expectedHref) throw new Error('The Word hyperlink changed. Select it again.');
  if (command.href === null) {
    paragraph.children.splice(paragraph.children.indexOf(hyperlink), 1, ...hyperlink.children);
  } else {
    const href = validatedWordHyperlink(command.href);
    if (href === current) return;
    const target = createEditableRunNode(context, { text: '', href });
    setOoxmlAttribute(hyperlink, ooxmlName('r', 'id', relationship), getOoxmlAttribute(target, relationship, 'id'));
    setOoxmlAttribute(hyperlink, wordName(context, 'anchor'), getOoxmlAttribute(target, context.wordNamespace, 'anchor'));
    setOoxmlAttribute(hyperlink, wordName(context, 'docLocation'), undefined);
  }
  if (!existingId || !existing?.type.endsWith('/hyperlink')) return;
  let referenced = false;
  visit(context.root, node => { if (getOoxmlAttribute(node, relationship, 'id') === existingId) referenced = true });
  if (!referenced) removePartRelationship(context.entries, context.partPath, existingId, context.partChanges);
}
