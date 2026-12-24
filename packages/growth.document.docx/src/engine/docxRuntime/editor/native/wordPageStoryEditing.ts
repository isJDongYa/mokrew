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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand, WordPartChanges } from '../../wordTypes.js';
import type { OoxmlDraftEntries, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { addWordImage } from './wordDocumentEditor.part07.js';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { newWordPart } from '../../ast/wordNodes.js';
import { posix } from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { resolveOoxmlInternalRelationshipTarget } from '@mokrew/document/opc/ooxml/packageModel';
import { removePartIfUnreferenced } from './wordDocumentEditor.part08.js';
import { pageStoryParagraphs, pageStoryText } from '../../wordPageStories.js';
import { wordWatermarkNodes } from '../../wordWatermarks.js';
import { cleanUnusedWatermarkParts, updateWordHeaderWatermark, wordWatermarkRequest } from './wordWatermarkEditing.js';
import { ensureWordSettingsPart, openWordSettingsPart, wordSettingsContext, writeWordSettingsPart } from './wordDocumentEditor.part04.js';
import { createRun, existingNamespacePrefix, insertWordPropertyChild, stableNamespacePrefix } from './wordDocumentEditor.part06.js';
import {
  attribute, directWordChild, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship, ensureWordChild, isWord,
  nextWordStoryPartPath, relationshipPartPath, relationshipTargetById, removeNode, setElementText, wordAttribute, wordElement,
  wordRelationshipNamespace, partRelationshipById, removePartRelationship, visit,
} from './wordDocumentEditor.part09.js';

import { insertWordSetting } from './wordSettingsOrder.js';
import { checkWordStoryRange, writeWordTextSelectionEdit } from './wordTextSelection.js';
import { formatWordRunRange } from './runFormatting.js';
import { patchParagraphFormat } from './wordDocumentEditor.part05.js';

const sectionPattern = /^word:section:(0|[1-9]\d*)$/u;
const storyTypes = new Set(['default', 'first', 'even']);
const storyKinds = new Set<'header'|'footer'>(['header', 'footer']);
const storyActions = new Set(['link', 'independent', 'setText', 'editRange', 'insertPageNumber', 'deletePageNumbers', 'clearStory', 'watermark', 'decorate']);
type StoryEdit = import('../../wordCommandInputs.js').PageStory & {options?:ReturnType<typeof wordWatermarkRequest>};
export function writeWordPageStory(entries: OoxmlDraftEntries, documentPartPath: string, context: WordAstContext, command: StoryEdit) {
  const parts = context.partChanges;
  if (command.action === 'oddEven') {
    setOddEven(documentPartPath, context, command.enabled);
    return;
  }
  const index = Number(sectionPattern.exec(command.sectionId)?.[1]);
  const sections = pageStorySections(context);
  const section = sections[index];
  if (!section) throw new Error(`DOCX section does not exist: ${command.sectionId}`);
  const attachFinalSection = () => {
    if (section === sections.at(-1) && !context.body.children.includes(section)) context.body.children.push(section);
  };
  if (command.action === 'firstPage') {
    setFirstPage(context, section, command.enabled);
    if (command.enabled) attachFinalSection();
    return;
  }
  if (!storyActions.has(command.action) || !storyKinds.has(command.story) || !storyTypes.has(command.type)) {
    throw new TypeError('Invalid DOCX page story action');
  }
  if (command.action === 'deletePageNumbers' && command.scope === 'section') {
    // Inspect the effective stories, including inherited variants, without
    // allocating a part or breaking a link for empty/locked-only stories.
    // The single-variant writer handles shared sources and protects the
    // following section before this section receives a changed story.
    let removed = 0;
    const preceding = sections.slice(0, index + 1).reverse();
    for (const story of storyKinds) for (const type of storyTypes) {
      const ref = preceding.map(owner => storyReference(owner, context, story, type)).find(Boolean);
      if (!ref) continue;
      const id = relationshipId(ref, context);
      const path = id && relationshipTargetById(parts, documentPartPath, id);
      if (!path || !parts.has(path)) throw new Error('DOCX page story part is missing');
      const root = parts.inspect(path).children.find(node => node.kind === 'element');
      if (!root || !isWord(root, story === 'header' ? 'hdr' : 'ftr')) throw new Error('Invalid DOCX page story part');
      const count = removePageNumbers(root, context, true);
      if (!count) continue;
      writeWordPageStory(entries, documentPartPath, context, omitUndefined({ ...command, scope: undefined, story, type }));
      removed += count;
    }
    if (!removed) throw new Error('本节中没有可移除的 PAGE 页码域。');
    return;
  }
  if (command.action === 'deletePageNumbers' && command.scope === 'document') {
    // A single part may back multiple sections or variants. Update it in
    // place exactly once so inherited stories and shared references stay linked.
    const seen = new Set<string>();
    let removed = 0;
    for (const owner of sections) for (const kind of storyKinds) for (const variant of storyTypes) {
      const ref = storyReference(owner, context, kind, variant);
      const id = ref && relationshipId(ref, context);
      const path = id && relationshipTargetById(parts, documentPartPath, id);
      if (!path || seen.has(path)) continue;
      seen.add(path);
      const doc = parts.read(path);
      const root = doc.children.find(node => node.kind === 'element');
      if (!root || !isWord(root, kind === 'header' ? 'hdr' : 'ftr')) throw new Error('Invalid DOCX page story part');
      const count = removePageNumbers(root, context);
      if (count) {
        parts.write(path, doc);
        removed += count;
      }
    }
    if (!removed) throw new Error('文档中没有可移除的 PAGE 页码域。');
    return;
  }
  const reference = storyReference(section, context, command.story, command.type);
  if (command.action === 'link') {
    if (index === 0) throw new Error('The first DOCX section has no preceding section');
    if (reference) {
      removeNode(section, reference);
      // A plain link only changes inheritance. The confirmation dialog
      // explicitly replaces the local text and may retire its unused part.
      if (command.discardDetached === true)
        retireStoryReference(documentPartPath, context, command.story, relationshipId(reference, context));
    }
    return;
  }
  const effective = reference ?? sections.slice(0, index).reverse()
    .map(candidate => storyReference(candidate, context, command.story, command.type)).find(Boolean);
  const relatedPart = (candidate: OoxmlXmlElement | undefined) => {
    const id = candidate && relationshipId(candidate, context);
    return id && relationshipTargetById(parts, documentPartPath, id);
  };
  // When enabling different even pages, seed missing variants with the currently
  // visible content. Never overwrite a stored even-page header or footer.
  const seed = command.action === 'independent' && command.copyDefault === true && command.type === 'even';
  const source = relatedPart(effective ?? (seed ? storyReference(section, context, command.story, 'default') : undefined));
  if (effective && (!source || !parts.has(source))) throw new Error('DOCX page story part is missing');
  const rootName = command.story === 'header' ? 'hdr' : 'ftr';
  if (command.action === 'clearStory') {
    if (!source) return;
    // A missing reference means inheritance. Bind a clean empty part instead
    // of removing the reference, or previous content could appear again.
    const following = sections[index+1];
    if (following && !storyReference(following, context, command.story, command.type)) {
      writeWordPageStory(entries, documentPartPath, context, {...command, action:'independent', sectionId:'word:section:'+(index+1)});
    }
    const previous = reference && relationshipId(reference, context);
    const target = nextWordStoryPartPath(parts, documentPartPath, command.story);
    const blank = newWordPart(context.wordNamespace, rootName, 'w', true);
    parts.write(target,blank);
    ensureContentTypeOverride(parts, '/'+target, 'application/vnd.openxmlformats-officedocument.wordprocessingml.'+command.story+'+xml');
    setStoryReference(documentPartPath, context, section, reference, target, command.story, command.type);
    attachFinalSection();
    if (previous) retireStoryReference(documentPartPath,context,command.story,previous);
    return target;
  }
  const doc = source ? parts.read(source)
    : newWordPart(context.wordNamespace, rootName, 'w', true);
  const root = doc.children.find(node => node.kind === 'element');
  if (root?.kind !== 'element' || root.name.localName !== rootName || root.name.namespaceUri !== context.wordNamespace) {
    throw new Error('Invalid DOCX page story part');
  }
  const storyContext = { ...context, root: root, wordPrefix: root.name.prefix || storyNamespacePrefix(root, 'w', context.wordNamespace) };
  ensureNamespace(root, storyContext.wordPrefix, context.wordNamespace);
  if (command.action === 'setText' && !setStoryText(root, storyContext, command)) return;
  if (command.action === 'editRange') {
    const { paragraph } = getStoryParagraph(root, storyContext, command.paragraph);
    const { startOffset, endOffset, text, expectedLength, format } = command;
    if (startOffset===undefined || endOffset===undefined) throw new Error('Missing story range');
    if (format) {
      if (!formatWordRunRange(storyContext, paragraph, { startOffset, endOffset, format }, false)) return;
    } else {
      checkWordStoryRange(paragraph, startOffset, endOffset);
      const change = omitUndefined({startOffset, endOffset, expectedLength, text, runs:command.runs, styleMode:command.styleMode});
      writeWordTextSelectionEdit(storyContext, command.split
        ? {kind:'word.splitAtSelection', ...change}
        : {kind:'word.editTextSelection', ...change}, paragraph);
    }
  }
  if (command.action === 'decorate' && !command.picture) decorateStory(root,storyContext,command);
  const positioned = command.action === 'insertPageNumber' && command.alignment !== undefined;
  if (command.action === 'insertPageNumber' && !positioned) insertPageNumber(root, storyContext, command.paragraph);
  if (command.action === 'deletePageNumbers' || positioned) {
    // A following section inheriting this variant must keep its old content.
    const following = sections[index + 1];
    if (following && !storyReference(following, context, command.story, command.type)) {
      writeWordPageStory(entries,documentPartPath,context,{...command,action:'independent',sectionId:'word:section:'+(index+1)});
    }
    if (command.alignment !== undefined && positioned) positionPageNumber(root, storyContext, command.alignment);
    else if (!removePageNumbers(root, storyContext)) throw new Error('此区域没有可移除的 PAGE 页码域。');
  }
  const shared = source && sections.some(candidate => childOoxmlElements(candidate).some(ref => ref !== reference
    && (isWord(ref, 'headerReference') || isWord(ref, 'footerReference')) && relatedPart(ref) === source));
  if (command.action === 'independent' && reference && !shared) return;
  let target = source;
  const editsLinkedStory = ['editRange','decorate'].includes(command.action) && Boolean(source);
  if ((!reference || shared) && !editsLinkedStory) {
    target = nextWordStoryPartPath(parts, documentPartPath, command.story);
    cloneStoryRelationships(parts, source, target);
    setStoryReference(documentPartPath, context, section, reference, target, command.story, command.type);
    attachFinalSection();
    ensureContentTypeOverride(parts, '/' + target, `application/vnd.openxmlformats-officedocument.wordprocessingml.${command.story}+xml`);
  }
  if (!target) throw new Error('DOCX page story part is missing');
  if (command.action === 'independent' && source) parts.fork(source, target);
  else {
    if (command.action === 'decorate' && command.picture) {
      // The relationship belongs to the effective story (including an
      // inherited one), not to document.xml. Keep the drawing in this part.
      const {paragraph}=getStoryParagraph(root,storyContext,command.paragraph);
      const marker=root.children.indexOf(paragraph);
      if (marker<0) throw new Error('请将光标放在页眉页脚的普通段落内。');
      const image=addWordImage(entries,target,storyContext,command.picture);
      const blank=childOoxmlElements(paragraph).every(child=>isWord(child,'pPr'));
      if (blank) {
        const properties=directWordChild(paragraph,'pPr');
        if (properties) image.children.unshift(properties);
        root.children[marker]=image;
      } else root.children.splice(marker+1,0,image);
    }
    const unused = command.action === 'watermark' && command.options ? updateWordHeaderWatermark(entries, target, storyContext, command.options) : [];
    if (!childOoxmlElements(root).length) root.children.push(wordElement(storyContext, 'p'));
    parts.write(target, doc);
    if (unused.length) cleanUnusedWatermarkParts(parts, target, root, unused);
  }
  return target;
}

// Relinking must not leave the overwritten local heading in an unused
// header/footer part. Inspect all markup, including unknown extensions and
// fallback branches, before retiring its document-local relationship. The
// package graph check protects other relationships to the same target.
function retireStoryReference(documentPartPath: string, context: WordAstContext, story: string, id: string | undefined) {
  const parts = context.partChanges;
  if (!id || !parts) return;
  const nodes = [context.root];
  while (nodes.length) {
    const node = nodes.pop();
    if (!node) break;
    if (node.attributes.some(attr => attr.value === id || attr.value.includes(id) && attr.value.split(/\s+/u).includes(id))) return;
    for (const child of childOoxmlElements(node)) nodes.push(child);
  }
  const relation = partRelationshipById(parts, documentPartPath, id, false);
  if (relation?.type !== wordRelationshipNamespace(context) + '/' + story) return;
  const path = resolveOoxmlInternalRelationshipTarget(documentPartPath, relation.target);
  if (!parts.has(path)) return;
  const root = parts.inspect(path).children.find(node => node.kind === 'element');
  if (!root || !isWord(root, story === 'header' ? 'hdr' : 'ftr')) return;
  removePartRelationship(parts, documentPartPath, id);
  removePartIfUnreferenced(parts, path);
  if (!parts.has(path)) retireStoryImages(parts, path, root, wordRelationshipNamespace(context));
}

// The removed story's relationships still exist in the input AST. Only
// collect images it actually embedded. Other parts (including unrecognised
// relationships and fallback owners) are checked against the current draft.
function retireStoryImages(parts: WordPartChanges, path: string, root: OoxmlXmlElement, namespace: string) {
  const model = parts.sourcePackage;
  const owner = model.relationshipSets.find((set) => set.sourcePart === path);
  if (!owner) return;
  const ids = new Set<string | undefined>();
  visit(root, node => {
    const { namespaceUri, localName } = node.name;
    if ((localName === 'blip' && ([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]).some(uri => uri === namespaceUri))
        || (localName === 'svgBlip' && namespaceUri === OOXML_NAMESPACE.drawingSvg))
      ids.add(getOoxmlAttribute(node, namespace, 'embed'));
    if (namespaceUri === OOXML_NAMESPACE.vml && (localName === 'imagedata' || localName === 'fill'))
      ids.add(getOoxmlAttribute(node, namespace, 'id'));
  });
  const targets = new Set(owner.relationships.filter((rel) => rel.targetMode === 'Internal'
    && rel.type === namespace + '/image' && ids.has(rel.id)).map((rel) => rel.resolvedTarget));
  if (!targets.size) return;
  for (const part of model.parts) {
    if (targets.has(part.path) && part.contentType?.startsWith('image/')
        && !model.relationshipSets.some((set) => set.sourcePart === part.path))
      removePartIfUnreferenced(parts, part.path);
  }
}

function pageStorySections(context: WordAstContext) {
  const sections = context.body.children.flatMap(node => {
    if (node.kind !== 'element') return [];
    if (isWord(node, 'sectPr')) return [node];
    const properties = isWord(node, 'p') && directWordChild(node, 'pPr');
    const section = properties && directWordChild(properties, 'sectPr');
    return section ? [section] : [];
  });
  if (!sections.length || !context.body.children.includes(itemAt(sections, sections.length - 1))) sections.push(wordElement(context, 'sectPr'));
  return sections;
}

export function writeWordSectionWatermarks(entries: OoxmlDraftEntries, documentPartPath: string, context: WordAstContext, command: WordCommand<'word.setSectionWatermark'>) {
  const options = wordWatermarkRequest(command);
  const sections = pageStorySections(context);
  const chosen = command.sectionId === undefined ? undefined : Number(sectionPattern.exec(command.sectionId)?.[1]);
  if (chosen !== undefined && !sections[chosen]) throw new Error('The DOCX watermark section was not found');
  const settings = openWordSettingsPart(documentPartPath, context);
  const on = (property: OoxmlXmlElement | undefined) => property && !['0','false','off'].includes(getOoxmlAttribute(property, context.wordNamespace, 'val') || '');
  const even = on(settings && directWordChild(settings.root, 'evenAndOddHeaders'));
  const getReference = (section: OoxmlXmlElement, type: string) => storyReference(section, context, 'header', type);
  const resolve = (index: number, type: string) => {
    const reference = sections.slice(0,index+1).reverse().map(section => getReference(section,type)).find(Boolean);
    const id = reference && relationshipId(reference,context);
    return id && relationshipTargetById(context.partChanges,documentPartPath,id);
  };
  const updated = new Set<string>();
  for (const [index,section] of sections.entries()) {
    if (chosen !== undefined && index !== chosen) continue;
    const types = ['default',...((on(directWordChild(section,'titlePg')) || resolve(index,'first')) ? ['first'] : []),
      ...((even || resolve(index,'even')) ? ['even'] : [])];
    for (const type of types) {
      const source = resolve(index,type);
      if (chosen === undefined && source && updated.has(source) && !getReference(section,type)) continue;
      if (options.type === 'remove') {
        if (!source || !context.partChanges.has(source)) continue;
        const root = context.partChanges.inspect(source).children.find(node=>node.kind==='element');
        if (!root || !wordWatermarkNodes(root).length) continue;
      }
      const next = sections[index+1];
      if (chosen !== undefined && next && !getReference(next,type)) {
        writeWordPageStory(entries,documentPartPath,context,{action:'independent',story:'header',sectionId:'word:section:'+(index+1),type});
      }
      const written = writeWordPageStory(entries,documentPartPath,context,{
        action:'watermark',story:'header',sectionId:'word:section:'+index,type,options,
      });
      if (written) updated.add(written);
    }
  }
}

function storyReference(section: OoxmlXmlElement, context: WordAstContext, story: string, type: string) {
  return childOoxmlElements(section).find(node => isWord(node, story + 'Reference')
    && (getOoxmlAttribute(node, context.wordNamespace, 'type') ?? 'default') === type);
}

function relationshipId(reference: OoxmlXmlElement, context: WordAstContext) {
  return getOoxmlAttribute(reference, wordRelationshipNamespace(context), 'id');
}

function setStoryReference(documentPartPath: string, context: WordAstContext, section: OoxmlXmlElement, reference: OoxmlXmlElement | undefined, target: string, story: string, type: string) {
  const namespace = wordRelationshipNamespace(context);
  const id = ensurePartRelationship(context.partChanges, documentPartPath, namespace + '/' + story,
    posix.relative(posix.dirname(documentPartPath), target), undefined);
  if (reference) {
    const name = reference.attributes.find(item => item.name.namespaceUri === namespace && item.name.localName === 'id')?.name;
    if (!name) throw new Error('Invalid DOCX page story reference');
    setOoxmlAttribute(reference, name, id);
    return;
  }
  const prefix = storyNamespacePrefix(context.root, 'r', namespace);
  ensureNamespace(context.root, prefix, namespace);
  insertWordPropertyChild(context, section, wordElement(context, story + 'Reference', [
    wordAttribute(context, 'type', type), attribute(ooxmlName(prefix, 'id', namespace), id),
  ]));
}

function cloneStoryRelationships(parts: WordPartChanges, source: string | undefined, target: string) {
  if (!source) return;
  const sourceRels = relationshipPartPath(source);
  if (!parts.has(sourceRels)) return;
  const targetRels = relationshipPartPath(target);
  if (posix.dirname(source) === posix.dirname(target)) {
    parts.fork(sourceRels, targetRels);
    return;
  }
  // The destination is normally word/. Preserve external links and resolve any source-directory-relative package links.
  const relations = parts.read(sourceRels);
  const root = relations.children.find((node: OoxmlXmlNode) => node.kind === 'element');
  if (!root) throw new Error('DOCX page story relationships have no root element');
  for (const rel of childOoxmlElements(root)) {
    if (rel.name.localName !== 'Relationship' || getOoxmlAttribute(rel, undefined, 'TargetMode') === 'External') continue;
    const current = getOoxmlAttribute(rel, undefined, 'Target');
    if (!current || current.startsWith('/')) continue;
    const absolute = posix.normalize(posix.join(posix.dirname(source), current));
    setOoxmlAttribute(rel, ooxmlName('', 'Target', ''), posix.relative(posix.dirname(target), absolute));
  }
  parts.write(targetRels, relations);
}

function setFirstPage(context: WordAstContext, section: OoxmlXmlElement, enabled: boolean | undefined) {
  if (typeof enabled !== 'boolean') throw new TypeError('Invalid DOCX different first page flag');
  const property = directWordChild(section, 'titlePg');
  if (property) setOoxmlAttribute(property, wordAttribute(context, 'val', '').name, enabled ? '1' : '0');
  else if (enabled) insertWordPropertyChild(context, section, wordElement(context, 'titlePg'));
}

function setOddEven(documentPartPath: string, context: WordAstContext, enabled: boolean | undefined) {
  if (typeof enabled !== 'boolean') throw new TypeError('Invalid DOCX different odd and even pages flag');
  const settings = enabled ? ensureWordSettingsPart(documentPartPath, context) : openWordSettingsPart(documentPartPath, context);
  if (!settings) return;
  const property = directWordChild(settings.root, 'evenAndOddHeaders');
  const settingsContext = wordSettingsContext(context, settings.root);
  const strict = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
  if (property) {
    const value = strict ? String(enabled) : enabled ? '1' : '0';
    setOoxmlAttribute(property, wordAttribute(settingsContext, 'val', '').name, value);
  } else if (enabled) {
    insertWordSetting(settings.root, wordElement(settingsContext, 'evenAndOddHeaders'));
  } else return;
  writeWordSettingsPart(context, settings);
}

function storyNamespacePrefix(root: OoxmlXmlElement, preferred: string, namespace: string) {
  return existingNamespacePrefix(root, namespace)
    ?? (getOoxmlAttribute(root, OOXML_NAMESPACE.xmlns, preferred) ? stableNamespacePrefix(namespace) : preferred);
}

function getStoryParagraph(root: OoxmlXmlElement, context: WordAstContext, index: number | undefined) {
  if (index === undefined || !Number.isSafeInteger(index) || index < 0) throw new TypeError('Invalid DOCX page story paragraph');
  const paragraphs = pageStoryParagraphs(root, context.wordNamespace);
  if (!paragraphs.length && index === 0) {
    const paragraph = wordElement(context, 'p');
    root.children.push(paragraph);
    return { paragraph, slots: [] };
  }
  const paragraph = paragraphs[index];
  if (!paragraph) throw new Error('DOCX page story paragraph was not found');
  return paragraph;
}

function setStoryText(root: OoxmlXmlElement, context: WordAstContext, command: StoryEdit) {
  const { text, slot } = command;
  if (typeof text !== 'string' || text.length > 100_000 || /[\x00-\x1f]/u.test(text)
      || slot === undefined || !Number.isSafeInteger(slot) || slot < 0) throw new TypeError('Invalid DOCX page story text');
  const { paragraph, slots } = getStoryParagraph(root, context, command.paragraph);
  if (!slots.length && slot === 0) {
    if (!text) return false;
    paragraph.children.push(createRun(context, { text }));
    return true;
  }
  const node = slots[slot];
  if (!node) throw new Error('DOCX page story text was not found');
  if (pageStoryText(node) === text) return false;
  setElementText(node, text);
  setOoxmlAttribute(node, ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), 'preserve');
  return true;
}

function removePageNumbers(root: OoxmlXmlElement, context: WordAstContext, inspectOnly = false) {
  let removed = 0;
  const attr = (node: OoxmlXmlElement,key: string) => getOoxmlAttribute(node, context.wordNamespace, key);
  const isPage = (value: string | undefined) => /^\s*PAGE(?:\s|$)/iu.test(value ?? '');
  const locked = (node: OoxmlXmlElement) => ['1','true','on'].includes(attr(node,'fldLock') ?? '');
  function visit(parent: OoxmlXmlElement) {
    let depth = 0, pending: OoxmlXmlElement[] | undefined, instruction = '', safe = true;
    const drop = new Set<OoxmlXmlNode>();
    for (const node of childOoxmlElements(parent)) {
      if (!depth && isWord(node,'fldSimple')) {
        if (isPage(attr(node,'instr')) && !locked(node)) { drop.add(node); removed++ }
        continue;
      }
      if (!isWord(node,'r')) {
        if (!depth) visit(node);
        else safe = false;
        continue;
      }
      if (pending) pending.push(node);
      const parts = childOoxmlElements(node).filter(part=>!isWord(part,'rPr'));
      for (const part of parts) {
        if (isWord(part,'fldChar')) {
          const kind = attr(part,'fldCharType');
          if (kind === 'begin') {
            if (!depth) {
              pending = [node];
              instruction = '';
              safe = !locked(part) && parts[0] === part;
            } else safe = false;
            depth++;
          } else if (kind === 'end' && depth && --depth === 0) {
            if (safe && pending && isPage(instruction) && parts.at(-1) === part) {
              for (const run of pending) drop.add(run);
              removed++;
            }
            pending = undefined;
          }
        } else if (depth && isWord(part,'instrText')) instruction += pageStoryText(part);
        else if (depth && !isWord(part,'t')) safe = false;
      }
    }
    if (!inspectOnly && drop.size) parent.children = parent.children.filter(node=>!drop.has(node));
  }
  visit(root);
  return removed;
}

function decorateStory(root: OoxmlXmlElement,context: WordAstContext,command: StoryEdit) {
  const {paragraph}=getStoryParagraph(root,context,command.paragraph);
  if (command.pageText !== undefined) {
    const templates: Record<string,string[]> = {
      dash: ['－ ', 'PAGE', ' －'], current: ['第 ', 'PAGE', ' 页'],
      total: ['共 ', 'NUMPAGES', ' 页'], both: ['第 ', 'PAGE', ' 页 共 ', 'NUMPAGES', ' 页'],
    };
    const tokens=templates[command.pageText];
    if (!tokens || !Object.hasOwn(templates,command.pageText)) throw new Error('Invalid DOCX page text template');
    for (const value of tokens) {
      if (value==='PAGE' || value==='NUMPAGES') {
        paragraph.children.push(wordElement(context,'fldSimple',[wordAttribute(context,'instr',' '+value+' ')],
          [createRun(context,{text:'1'})]));
      } else paragraph.children.push(createRun(context,{text:value}));
    }
  } else if (command.paragraphFormat) {
    patchParagraphFormat(context,paragraph,command.paragraphFormat);
  } else if (command.ruleColor!==undefined && command.rule===undefined) {
    if (typeof command.ruleColor!=='string' || !/^#[a-f0-9]{6}$/iu.test(command.ruleColor)) throw new Error('Invalid header line color');
    // A color-only change keeps the complete border, including spacing,
    // width, shadow, the other edges and attributes owned by extensions.
    let edge=paragraph;
    for (const name of ['pPr','pBdr',command.story==='header'?'bottom':'top']) {
      const nodes=childOoxmlElements(edge).filter(child=>isWord(child,name));
      if (nodes.length!==1) throw new Error('Missing or ambiguous page story border: '+name);
      edge=itemAt(nodes,0);
    }
    const style=getOoxmlAttribute(edge,context.wordNamespace,'val');
    if (!style || style==='none' || style==='nil') throw new Error('No page story border to recolor');
    edge.attributes=edge.attributes.filter(attr=>attr.name.namespaceUri!==context.wordNamespace||
      !['themeColor','themeShade','themeTint'].includes(attr.name.localName));
    setOoxmlAttribute(edge,wordAttribute(context,'color','').name,command.ruleColor.slice(1).toUpperCase());
  } else if (command.rule && ['single','double','dotted','dashed','dotDash','triple','thinThickMediumGap','thickThinMediumGap',
    'wave','doubleWave','dashDotStroked','threeDEmboss','none'].includes(command.rule)) {
    const pPr=ensureWordChild(context,paragraph,'pPr',0);
    let borders=directWordChild(pPr,'pBdr');
    if (!borders) {
      borders=wordElement(context,'pBdr');
      insertWordPropertyChild(context,pPr,borders);
    }
    const edge=command.story==='header'?'bottom':'top';
    const old=directWordChild(borders,edge);
    if (old) removeNode(borders,old);
    if (command.rule!=='none') {
      if (command.ruleColor!==undefined && !/^#[a-f0-9]{6}$/iu.test(command.ruleColor)) throw new Error('Invalid header line color');
      const weight = ['single','dotted','dashed','dotDash'].includes(command.rule) ? '6' : '24';
      const rule=wordElement(context,edge,[wordAttribute(context,'val',command.rule),wordAttribute(context,'sz',weight),
        wordAttribute(context,'space','2'),wordAttribute(context,'color',command.ruleColor?.slice(1).toUpperCase()??'auto')]);
      insertWordPropertyChild(context,borders,rule);
    }
    if (!childOoxmlElements(borders).length) removeNode(pPr,borders);
  } else if (command.tab && ['left','center','right'].includes(command.tab)) {
    const tab=wordElement(context,'ptab',[wordAttribute(context,'alignment',command.tab),
      wordAttribute(context,'relativeTo','margin'),wordAttribute(context,'leader','none')]);
    paragraph.children.push(wordElement(context,'r',[],[tab]));
  } else if (command.field && ['DATE','NUMPAGES'].includes(command.field)) {
    const date=command.field==='DATE', mask=command.dateFormat??'yyyy-MM-dd';
    const patterns:Record<string,RegExp>={
      'yyyy-MM-dd':/^\d{4}-\d{2}-\d{2}$/u, 'yyyy年M月d日':/^\d{4}年\d{1,2}月\d{1,2}日$/u,
      'yyyy/MM/dd':/^\d{4}\/\d{2}\/\d{2}$/u, 'yyyy-MM-dd HH:mm':/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/u,
      'HH:mm:ss':/^\d{2}:\d{2}:\d{2}$/u, 'HH:mm':/^\d{2}:\d{2}$/u,
    };
    if (command.result===undefined || (date ? !Object.hasOwn(patterns,mask)||!patterns[mask]?.test(command.result) : !/^\d+$/u.test(command.result))) {
      throw new Error('Invalid DOCX header field');
    }
    const instruction=date?' DATE \\@ "'+mask+'" ':' NUMPAGES ';
    const text=createRun(context,{text:command.result});
    const field=date&&command.fixed===true?text:wordElement(context,'fldSimple',[wordAttribute(context,'instr',instruction)],[text]);
    const offset=command.fieldOffset;
    if (offset===undefined) paragraph.children.push(field);
    else {
      if (!Number.isInteger(offset)||offset<0||offset>wordVisibleTextLength(paragraph)) throw new Error('Invalid DOCX header position');
      const split=splitWordChildrenAtOffset(context,paragraph.children,offset);
      paragraph.children=[...split.before,field,...split.after];
    }
  } else throw new Error('Unknown DOCX header tool');
}

function positionPageNumber(root: OoxmlXmlElement, context: WordAstContext, alignment: string) {
  if (!['left','center','right'].includes(alignment)) throw new TypeError('Invalid DOCX page number alignment');
  // A single existing PAGE belongs to the whole line, including its literal
  // label and formatting. Realign that paragraph without rebuilding the field.
  const existing=removePageNumbers(root,context,true)===1
    ? childOoxmlElements(root).find(p=>isWord(p,'p')&&removePageNumbers(p,context,true)===1)
    : undefined;
  let paragraph=existing;
  if (!paragraph) {
    removePageNumbers(root,context);
    paragraph=childOoxmlElements(root).at(-1);
    if (!paragraph || !isWord(paragraph,'p') || childOoxmlElements(paragraph).some(n=>!isWord(n,'pPr'))) {
      paragraph = wordElement(context,'p');
      root.children.push(paragraph);
    }
  }
  const properties = ensureWordChild(context,paragraph,'pPr',0);
  const current = directWordChild(properties,'jc');
  if (current) removeNode(properties,current);
  insertWordPropertyChild(context,properties,wordElement(context,'jc',[wordAttribute(context,'val',alignment)]));
  if (!existing) appendPageField(context, paragraph);
}

function insertPageNumber(root: OoxmlXmlElement, context: WordAstContext, index: number|undefined) {
  const { paragraph } = getStoryParagraph(root, context, index);
  appendPageField(context,paragraph);
}

function appendPageField(context: WordAstContext, paragraph: OoxmlXmlElement) {
  paragraph.children.push(wordElement(context, 'fldSimple', [wordAttribute(context, 'instr', ' PAGE ')], [
    createRun(context, { text: '1' }),
  ]));
}
