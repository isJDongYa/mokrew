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
import type { WordFieldCache } from '../../wordCommandInputs.js';
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import type { OoxmlDraftEntries, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { cacheNamespace } from '../../fieldCache.js';
import { OOXML_NAMESPACE, ooxmlName, cloneOoxmlNode, getOoxmlAttribute, setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/index';
import { scanWordParagraphFields, wordFieldText, wordFieldValue } from '../../wordFieldNodes.js';
import { activeWordElements, requireParagraph } from './wordDocumentEditor.part04.js';
import { createRun } from './wordDocumentEditor.part06.js';
import { addWordImage } from './wordDocumentEditor.part07.js';
import { removeRelationshipAndUnusedPart } from './wordDocumentEditor.part08.js';
import { directWordChild, ensureIgnorableNamespace, ensureNamespace, findParent, isWord, partRelationshipById, wordName, wordRelationshipNamespace } from './wordDocumentEditor.part09.js';

export function markFieldRefresh(context: WordAstContext,anchor: OoxmlXmlElement,command: Pick<WordFieldCache,'stamp'|'revisionDate'>) {
  if(!command.stamp)return;
  let prefix='mkField',suffix=0;
  for(;;){
    const existing=getOoxmlAttribute(context.root,OOXML_NAMESPACE.xmlns,prefix);
    if(!existing||existing===cacheNamespace)break;
    prefix='mkField'+(++suffix);
  }
  ensureIgnorableNamespace(context.root,prefix,cacheNamespace);
  const updatedAt=command.revisionDate??new Date().toISOString();
  for(const [name,value] of Object.entries({...command.stamp,updatedAt}))
    setOoxmlAttribute(anchor,ooxmlName(prefix,name,cacheNamespace),value);
}

export function markLinkedFieldRefresh(context: WordAstContext, command: WordFieldCache) {
  const paragraph = requireParagraph(context, command.paragraphId);
  const active = activeWordElements(context);
  const field = scanWordParagraphFields(paragraph, node => active.has(node)).fields[command.ordinal];
  if (!field) throw new Error('The DOCX linked field changed before refresh');
  const anchor = field.kind === 'simple' ? field.field : field.begin;
  const code = field?.kind === 'simple' ? wordFieldValue(anchor, 'instr')
    : field?.instructionParts.map(wordFieldText).join('');
  if (!anchor || code?.trim() !== command.instruction || /^(?:1|true|on)$/iu.test(wordFieldValue(anchor, 'fldLock') ?? '')) {
    throw new Error('The DOCX linked field changed before refresh');
  }
  markFieldRefresh(context,anchor,command);
  return { paragraph, field, anchor };
}

export function writeWordLinkedFieldCache(entries: OoxmlDraftEntries, path: string, context: WordAstContext, command: WordCommand<'word.writeLinkedFieldCache'>) {
  const { paragraph, field, anchor } = markLinkedFieldRefresh(context, command);
  const makeRuns = () => {
    if (!command.picture) return command.runs.map(run => createRun(context, run));
    const imageParagraph = addWordImage(entries, path, context, command.picture);
    const run = directWordChild(imageParagraph, 'r');
    if (!run) throw new Error('Missing linked image run');
    if (context.wordPrefix !== 'w') ensureNamespace(run, 'w', context.wordNamespace);
    return [run];
  };
  let removed: OoxmlXmlNode[];
  if (field.kind === 'simple') {
    removed = field.field.children;
    if (removed.some(node => node.kind === 'element' && !isWord(node, 'r'))) throw new Error('Unsupported content in the DOCX linked field result');
    field.field.children = makeRuns();
  } else {
    if (!field.separate || !field.end) throw new Error('The DOCX linked field needs a result separator');
    const start = findParent(paragraph, field.separate);
    const end = findParent(paragraph, field.end);
    const container = start && findParent(paragraph, start);
    if (!container || !end || findParent(paragraph, end) !== container
      || !isWord(start, 'r') || !isWord(end, 'r')) throw new Error('The DOCX linked field crosses an incompatible run boundary');
    const from = container.children.indexOf(start), to = container.children.indexOf(end);
    const between = container.children.slice(from + 1, to);
    if (between.some(node => node.kind === 'element' && !isWord(node, 'r'))) throw new Error('Unsupported content in the DOCX linked field result');
    const leftIndex = start.children.indexOf(field.separate), rightIndex = end.children.indexOf(field.end);
    const left = start.children.slice(0, leftIndex + 1);
    const saved = end.children.slice(rightIndex);
    const right = cloneOoxmlNode(end);
    right.children = [...right.children.filter((node): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, 'rPr')), ...saved];
    const removedContents = start === end ? start.children.slice(leftIndex + 1, rightIndex)
      : [...start.children.slice(leftIndex + 1), ...between, ...end.children.slice(0, rightIndex)];
    if (removedContents.some(node => node.kind === 'element' && isWord(node, 'fldChar'))) throw new Error('The DOCX linked field includes nested instructions');
    removed = removedContents;
    start.children = left;
    container.children.splice(from + 1, to - from, ...makeRuns(), right);
  }
  setOoxmlAttribute(anchor, wordName(context, 'dirty'), undefined);
  pruneOldPictureCaches(path, context, removed);
}

function pruneOldPictureCaches(path: string, context: WordAstContext, removed: OoxmlXmlNode[]) {
  const ns = wordRelationshipNamespace(context);
  const ids = new Set<string>();
  visitOoxmlElements({ children: removed }, node => {
    const id = getOoxmlAttribute(node, ns, 'embed');
    if (id) ids.add(id);
  });
  if (!ids.size) return;
  visitOoxmlElements(context.root, node => {
    for (const attr of node.attributes) if (attr.name.namespaceUri === ns) ids.delete(attr.value);
  });
  for (const id of ids) {
    const rel = partRelationshipById(context.partChanges, path, id, true);
    if (rel?.type.endsWith('/image')) removeRelationshipAndUnusedPart(context.partChanges, path, id);
  }
}
