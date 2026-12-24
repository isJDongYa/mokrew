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
import type { OfficePackage, OoxmlDraftEntries, OoxmlQualifiedName, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import {coverDesigns} from '@mokrew/docx-shared/cover-pages';
import {buildCover} from './wordCoverDesign.js';
import { posix } from 'node:path';
import { cloneOoxmlNode, findOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE, ooxmlName, setOoxmlAttribute,
  visitOoxmlElements } from '@mokrew/document/opc/ooxml/index';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import { ensureStableContextStructuralIdentifiers, ensureStableParagraphIdentifiers } from './wordDocumentEditor.part04.js';
import { nextNumericId } from './wordDocumentEditor.part05.js';
import { createPageBreak } from './wordDocumentEditor.part07.js';
import { removeRelationshipAndUnusedPart } from './wordDocumentEditor.part08.js';
import { directWordChild, ensureNamespace, ensurePartRelationship, isWord, partRelationshipById, unqualifiedAttribute,
  wordElement, wordName, wordRelationshipNamespace, wordValElement } from './wordDocumentEditor.part09.js';

const wrapNames = new Set(['sectPr', 'altChunk', 'ins', 'del', 'moveFrom', 'moveTo', 'object', 'subDoc',
  'commentRangeStart', 'commentRangeEnd', 'footnoteReference', 'endnoteReference', 'bookmarkStart', 'bookmarkEnd']);

const wordChild = (node: OoxmlXmlElement | undefined, name: string) => node && directWordChild(node, name);
const children = (node: Pick<OoxmlXmlElement, "children"> | undefined) => node?.children?.filter(child => child.kind === 'element') ?? [];
const val = (element: OoxmlXmlElement | undefined, name: string) => getOoxmlAttribute(wordChild(element, name), element?.name.namespaceUri, 'val');
const coverGallery = (name: string | undefined) => name === 'coverPg' || name?.trim().toLowerCase() === 'cover pages';
const prefixNamespace = (root: OoxmlXmlElement, name: OoxmlQualifiedName) => {
  if (name?.prefix && name.prefix !== 'xml' && name.prefix !== 'xmlns' && name.namespaceUri) ensureNamespace(root, name.prefix, name.namespaceUri);
};

export function writeWordCoverPage(entries: OoxmlDraftEntries, pkg: OfficePackage, context: WordAstContext, command: WordCommand<'word.insertCoverPage'>) {
  const main = context.partPath;
  const old = children(context.body)[0];
  const oldProperties = old && isWord(old, 'sdt') ? wordChild(old,'sdtPr') : undefined;
  const existingCover = coverGallery(val(wordChild(oldProperties,'docPartObj'),'docPartGallery')) ? old : undefined;
  if (existingCover && ['sdtLocked','contentLocked','sdtContentLocked'].includes(val(oldProperties,'lock') ?? ''))
    throw new Error('请先解除封面内容控件的锁定。');
  const namespace = wordRelationshipNamespace(context);
  const oldImageIDs = new Set<string>();
  if (existingCover) visitOoxmlElements({children:[existingCover]},node=>{
    if (wrapNames.has(node.name.localName)) throw new Error('封面含分节、批注或修订，无法无损移除。');
    const id = getOoxmlAttribute(node,namespace,'embed');
    if (id) oldImageIDs.add(id);
  });
  if (command.remove === true) {
    if (!existingCover) throw new Error('文档开头没有可移除的封面部件。');
    context.body.children.splice(context.body.children.indexOf(existingCover),1);
    pruneCoverImages(main,context,namespace,oldImageIDs);
    return;
  }
  const occupiedDrawingIDs = new Set<string>();
  const sdtIDs = new Set<string | undefined>(findOoxmlElements(context.root, context.wordNamespace, 'sdtPr').map(node => val(node, 'id')));
  visitOoxmlElements(context.root, node => {
    const id = node.name.localName === 'docPr' ? getOoxmlAttribute(node, '', 'id') : undefined;
    if (id !== undefined) occupiedDrawingIDs.add(id);
  });
  if (command.entryName === undefined) throw new Error('Missing DOCX cover entry name');
  const design=coverDesigns.find(item=>item.id===command.template);
  if (design && !command.area) throw new Error('Missing DOCX cover area');
  const {cover,entryCategory}=design && command.area ?
    {cover:buildCover(context,design,command.area,occupiedDrawingIDs),entryCategory:design.category} :
    importCover(entries,pkg,context,command,sdtIDs,occupiedDrawingIDs);
  const last = cover.at(-1);
  const hasBreak = last && findOoxmlElements(last, context.wordNamespace, 'br').some(node => getOoxmlAttribute(node, context.wordNamespace, 'type') === 'page');
  if (!hasBreak) cover.push(createPageBreak(context));
  const newCover = wordElement(context, 'sdt', [], [
    wordElement(context, 'sdtPr', [], [
      wordValElement(context, 'alias', command.entryName), wordValElement(context, 'id', nextNumericId(sdtIDs, 1)),
      wordElement(context, 'docPartObj', [], [wordValElement(context, 'docPartGallery', 'Cover Pages'),
        ...(entryCategory ? [wordValElement(context, 'docPartCategory', entryCategory)] : []), wordElement(context, 'docPartUnique')]),
    ]),
    wordElement(context, 'sdtContent', [], cover),
  ]);
  if (existingCover) context.body.children.splice(context.body.children.indexOf(existingCover), 1, newCover);
  else context.body.children.unshift(newCover);
  ensureStableContextStructuralIdentifiers(context, ensureStableParagraphIdentifiers(context));
  pruneCoverImages(main,context,namespace,oldImageIDs);
}

function importCover(entries: OoxmlDraftEntries,pkg: OfficePackage,context: WordAstContext,command: WordCommand<'word.insertCoverPage'>,sdtIDs: Set<string | undefined>,occupiedDrawingIDs: Set<string>) {
  const main=context.partPath,namespace=wordRelationshipNamespace(context);
  const glossaryRel = [...parseRelationships(pkg, main).values()].find(item => item.type.endsWith('/glossaryDocument') && item.targetMode !== 'External');
  if (!glossaryRel) throw new Error('This DOCX has no native cover page gallery');
  const location = glossaryRel.target;
  const glossary = context.partChanges.inspect(location);
  const root = children(glossary).find(node => isWord(node, 'glossaryDocument'));
  const entriesInGallery = children(wordChild(root, 'docParts')).filter(node => isWord(node, 'docPart'));
  const selected = command.ordinal === undefined ? undefined : entriesInGallery[command.ordinal];
  const properties = selected && wordChild(selected, 'docPartPr');
  const category = wordChild(properties, 'category');
  if (!properties || val(properties, 'name') !== command.entryName || !coverGallery(val(category, 'gallery'))) {
    throw new Error('The DOCX cover-page gallery changed before insertion');
  }
  const blocks = children(wordChild(selected, 'docPartBody'));
  if (!blocks.length || blocks.length > 100 || blocks.some(item => !isWord(item, 'p') && !isWord(item, 'tbl'))) {
    throw new Error('The selected DOCX cover needs native paragraphs or tables');
  }

  const sourceRelations = parseRelationships(pkg, location);
  const translated = new Map<string,string>();
  let drawings = 0;
  const cover = blocks.map(item => {
    const copy = cloneOoxmlNode(item);
    visitOoxmlElements({ children: [copy] }, node => {
      if (wrapNames.has(node.name.localName)) throw new Error('The DOCX cover template includes unsupported embedded structures');
      prefixNamespace(context.root, node.name);
      for (const attr of node.attributes) {
        prefixNamespace(context.root, attr.name);
        if (attr.name.namespaceUri !== namespace) continue;
        if (!translated.has(attr.value)) {
          const relation = sourceRelations.get(attr.value);
          if (!relation || relation.targetMode === 'External' || !relation.type.endsWith('/image') || !entries.has(relation.target)) {
            throw new Error('The DOCX cover points to a missing or external gallery asset');
          }
          const target = posix.relative(posix.dirname(main), relation.target);
          translated.set(attr.value, ensurePartRelationship(context.partChanges, main, relation.type, target, 'Internal'));
        }
        attr.value = translated.get(attr.value) ?? attr.value;
      }
      if (isWord(node, 'p') || isWord(node, 'tr')) {
        for (const name of ['paraId','textId']) setOoxmlAttribute(node, ooxmlName('w14', name, OOXML_NAMESPACE.word2010), undefined);
      }
      setOoxmlAttribute(node, ooxmlName('mkid', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers), undefined);
      if (node.name.localName === 'docPr') {
        if (++drawings > 25) throw new Error('The DOCX cover contains too many drawings');
        const id = nextNumericId(occupiedDrawingIDs, 1);
        occupiedDrawingIDs.add(id);
        setOoxmlAttribute(node, unqualifiedAttribute('id', id).name, id);
      }
      if (isWord(node, 'sdtPr')) {
        const marker = wordChild(node, 'id');
        const id = nextNumericId(sdtIDs, 1);
        sdtIDs.add(id);
        if (marker) setOoxmlAttribute(marker, wordName(context, 'val'), id);
        else node.children.unshift(wordValElement(context, 'id', id));
      }
    });
    return copy;
  });
  return {cover,entryCategory:val(category,'name')};
}

function pruneCoverImages(main: string,context: WordAstContext,namespace: string,oldImageIDs: Set<string>) {
  if (oldImageIDs.size) {
    visitOoxmlElements(context.root, node => {
      for (const attr of node.attributes) if (attr.name.namespaceUri === namespace) oldImageIDs.delete(attr.value);
    });
    for (const id of oldImageIDs) {
      const relation = partRelationshipById(context.partChanges, main, id, true);
      if (relation?.type.endsWith('/image')) removeRelationshipAndUnusedPart(context.partChanges, main, id);
    }
  }
}
