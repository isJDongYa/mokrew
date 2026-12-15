// @ts-nocheck
import { newWordPart } from './wordNodes.js';
import { posix } from 'node:path';
import {
  OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlName, parseOoxmlXml, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/index';
import { pageStoryParagraphs, pageStoryText } from '../../wordPageStories.js';
import { wordWatermarkNodes } from '../../wordWatermarks.js';
import { cleanUnusedWatermarkParts, updateWordHeaderWatermark, wordWatermarkRequest } from './wordWatermarkEditing.js';
import { ensureWordSettingsPart, openWordSettingsPart, wordSettingsContext, writeWordSettingsPart } from './wordDocumentEditor.part04.js';
import { createRun, existingNamespacePrefix, insertWordPropertyChild, stableNamespacePrefix } from './wordDocumentEditor.part06.js';
import {
  attribute, directWordChild, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship, ensureWordChild, isWord,
  nextWordStoryPartPath, relationshipPartPath, relationshipTargetById, removeNode, setElementText, wordAttribute, wordElement,
  wordRelationshipNamespace,
} from './wordDocumentEditor.part09.js';

import { insertWordSetting } from './wordSettingsOrder.js';
import { writeWordTextSelectionEdit } from './wordTextSelection.js';
import { formatWordRunRange } from './runFormatting.js';

const sectionPattern = /^word:section:(0|[1-9]\d*)$/u;
const storyTypes = new Set(['default', 'first', 'even']);
const storyKinds = new Set(['header', 'footer']);
const storyActions = new Set(['link', 'independent', 'setText', 'editRange', 'insertPageNumber', 'deletePageNumbers', 'watermark', 'decorate']);
export function writeWordPageStory(entries, documentPartPath, context, command) {
  const parts = context.partChanges;
  if (command.action === 'oddEven') {
    setOddEven(entries, documentPartPath, context, command.enabled);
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
  if (command.action === 'deletePageNumbers' && command.scope === 'document') {
    // A single part may back multiple sections or variants. Update it in
    // place exactly once so inherited stories and shared references stay linked.
    const seen = new Set();
    let removed = 0;
    for (const owner of sections) for (const kind of storyKinds) for (const variant of storyTypes) {
      const ref = storyReference(owner, context, kind, variant);
      const id = ref && relationshipId(ref, context);
      const path = id && relationshipTargetById(entries, documentPartPath, id, parts);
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
    if (reference) removeNode(section, reference);
    return;
  }
  if (command.action === 'independent' && reference) return;
  const effective = reference ?? sections.slice(0, index).reverse()
    .map(candidate => storyReference(candidate, context, command.story, command.type)).find(Boolean);
  const relatedPart = candidate => {
    const id = candidate && relationshipId(candidate, context);
    return id && relationshipTargetById(entries, documentPartPath, id, parts);
  };
  // When enabling different even pages, seed missing variants with the currently
  // visible content. Never overwrite a stored even-page header or footer.
  const seed = command.action === 'independent' && command.copyDefault === true && command.type === 'even';
  const source = relatedPart(effective ?? (seed ? storyReference(section, context, command.story, 'default') : undefined));
  if (effective && (!source || !parts.has(source))) throw new Error('DOCX page story part is missing');
  const rootName = command.story === 'header' ? 'hdr' : 'ftr';
  const doc = source ? parts.read(source)
    : newWordPart(context.wordNamespace, rootName, 'w', true);
  const root = doc.children.find(node => node.kind === 'element');
  if (!root || root.name.localName !== rootName || root.name.namespaceUri !== context.wordNamespace) {
    throw new Error('Invalid DOCX page story part');
  }
  const storyContext = { ...context, root, wordPrefix: root.name.prefix || storyNamespacePrefix(root, 'w', context.wordNamespace) };
  ensureNamespace(root, storyContext.wordPrefix, context.wordNamespace);
  if (command.action === 'setText' && !setStoryText(root, storyContext, command)) return;
  if (command.action === 'editRange') {
    const { paragraph } = getStoryParagraph(root, storyContext, command.paragraph);
    const { startOffset, endOffset, text, expectedLength, format } = command;
    if (format) {
      if (!formatWordRunRange(storyContext, paragraph, { startOffset, endOffset, format }, false)) return;
    } else {
      writeWordTextSelectionEdit(storyContext, {
        kind: command.split ? 'word.splitAtSelection' : 'word.editTextSelection',
        startOffset, endOffset, expectedLength, text, runs:command.runs, styleMode:command.styleMode,
      }, paragraph);
    }
  }
  if (command.action === 'decorate') decorateStory(root,storyContext,command);
  const positioned = command.action === 'insertPageNumber' && command.alignment !== undefined;
  if (command.action === 'insertPageNumber' && !positioned) insertPageNumber(root, storyContext, command.paragraph);
  if (command.action === 'deletePageNumbers' || positioned) {
    // A following section inheriting this variant must keep its old content.
    const following = sections[index + 1];
    if (following && !storyReference(following, context, command.story, command.type)) {
      writeWordPageStory(entries,documentPartPath,context,{...command,action:'independent',sectionId:'word:section:'+(index+1)});
    }
    const removed = removePageNumbers(root, storyContext);
    if (positioned) positionPageNumber(root, storyContext, command.alignment);
    else if (!removed) throw new Error('此区域没有可移除的 PAGE 页码域。');
  }
  const shared = source && sections.some(candidate => childOoxmlElements(candidate).some(ref => ref !== reference
    && (isWord(ref, 'headerReference') || isWord(ref, 'footerReference')) && relatedPart(ref) === source));
  let target = source;
  const editsLinkedStory = ['editRange','decorate'].includes(command.action) && Boolean(source);
  if ((!reference || shared) && !editsLinkedStory) {
    target = nextWordStoryPartPath(parts, documentPartPath, command.story);
    cloneStoryRelationships(parts, source, target);
    setStoryReference(entries, documentPartPath, context, section, reference, target, command.story, command.type);
    attachFinalSection();
    ensureContentTypeOverride(entries, '/' + target, `application/vnd.openxmlformats-officedocument.wordprocessingml.${command.story}+xml`, parts);
  }
  if (command.action === 'independent' && source) parts.fork(source, target);
  else {
    const unused = command.action === 'watermark' ? updateWordHeaderWatermark(entries, target, storyContext, command.options) : [];
    if (!childOoxmlElements(root).length) root.children.push(wordElement(storyContext, 'p'));
    parts.write(target, doc);
    if (unused.length) cleanUnusedWatermarkParts(entries, target, root, unused, parts);
  }
  return target;
}

function pageStorySections(context) {
  const sections = context.body.children.flatMap(node => {
    if (node.kind !== 'element') return [];
    if (isWord(node, 'sectPr')) return [node];
    const properties = isWord(node, 'p') && directWordChild(node, 'pPr');
    const section = properties && directWordChild(properties, 'sectPr');
    return section ? [section] : [];
  });
  if (!context.body.children.includes(sections.at(-1))) sections.push(wordElement(context, 'sectPr'));
  return sections;
}

export function writeWordSectionWatermarks(entries, documentPartPath, context, command) {
  const options = wordWatermarkRequest(command);
  const sections = pageStorySections(context);
  const chosen = command.sectionId === undefined ? undefined : Number(sectionPattern.exec(command.sectionId)?.[1]);
  if (chosen !== undefined && !sections[chosen]) throw new Error('The DOCX watermark section was not found');
  const settings = openWordSettingsPart(entries, documentPartPath, context);
  const on = property => property && !['0','false','off'].includes(getOoxmlAttribute(property, context.wordNamespace, 'val') || '');
  const even = on(settings && directWordChild(settings.root, 'evenAndOddHeaders'));
  const getReference = (section, type) => storyReference(section, context, 'header', type);
  const resolve = (index, type) => {
    const reference = sections.slice(0,index+1).reverse().map(section => getReference(section,type)).find(Boolean);
    const id = reference && relationshipId(reference,context);
    return id && relationshipTargetById(entries,documentPartPath,id,context.partChanges);
  };
  const updated = new Set();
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

function storyReference(section, context, story, type) {
  return childOoxmlElements(section).find(node => isWord(node, story + 'Reference')
    && (getOoxmlAttribute(node, context.wordNamespace, 'type') ?? 'default') === type);
}

function relationshipId(reference, context) {
  return getOoxmlAttribute(reference, wordRelationshipNamespace(context), 'id');
}

function setStoryReference(entries, documentPartPath, context, section, reference, target, story, type) {
  const namespace = wordRelationshipNamespace(context);
  const id = ensurePartRelationship(entries, documentPartPath, namespace + '/' + story,
    posix.relative(posix.dirname(documentPartPath), target), undefined, context.partChanges);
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

function cloneStoryRelationships(parts, source, target) {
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
  const root = relations.children.find(node => node.kind === 'element');
  for (const rel of childOoxmlElements(root)) {
    if (rel.name.localName !== 'Relationship' || getOoxmlAttribute(rel, undefined, 'TargetMode') === 'External') continue;
    const current = getOoxmlAttribute(rel, undefined, 'Target');
    if (!current || current.startsWith('/')) continue;
    const absolute = posix.normalize(posix.join(posix.dirname(source), current));
    setOoxmlAttribute(rel, ooxmlName('', 'Target', ''), posix.relative(posix.dirname(target), absolute));
  }
  parts.write(targetRels, relations);
}

function setFirstPage(context, section, enabled) {
  if (typeof enabled !== 'boolean') throw new TypeError('Invalid DOCX different first page flag');
  const property = directWordChild(section, 'titlePg');
  if (property) setOoxmlAttribute(property, wordAttribute(context, 'val', '').name, enabled ? '1' : '0');
  else if (enabled) insertWordPropertyChild(context, section, wordElement(context, 'titlePg'));
}

function setOddEven(entries, documentPartPath, context, enabled) {
  if (typeof enabled !== 'boolean') throw new TypeError('Invalid DOCX different odd and even pages flag');
  const settings = enabled ? ensureWordSettingsPart(entries, documentPartPath, context) : openWordSettingsPart(entries, documentPartPath, context);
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
  writeWordSettingsPart(entries, context, settings);
}

function storyNamespacePrefix(root, preferred, namespace) {
  return existingNamespacePrefix(root, namespace)
    ?? (getOoxmlAttribute(root, OOXML_NAMESPACE.xmlns, preferred) ? stableNamespacePrefix(namespace) : preferred);
}

function getStoryParagraph(root, context, index) {
  if (!Number.isSafeInteger(index) || index < 0) throw new TypeError('Invalid DOCX page story paragraph');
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

function setStoryText(root, context, command) {
  const { text, slot } = command;
  if (typeof text !== 'string' || text.length > 100_000 || /[\x00-\x1f]/u.test(text)
      || !Number.isSafeInteger(slot) || slot < 0) throw new TypeError('Invalid DOCX page story text');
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

function removePageNumbers(root, context) {
  let removed = 0;
  const attr = (node,key) => getOoxmlAttribute(node, context.wordNamespace, key);
  const isPage = value => /^\s*PAGE(?:\s|$)/iu.test(value ?? '');
  const locked = node => ['1','true','on'].includes(attr(node,'fldLock'));
  function visit(parent) {
    let depth = 0, pending, instruction = '', safe = true;
    const drop = new Set();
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
            if (safe && isPage(instruction) && parts.at(-1) === part) {
              for (const run of pending) drop.add(run);
              removed++;
            }
            pending = undefined;
          }
        } else if (depth && isWord(part,'instrText')) instruction += pageStoryText(part);
        else if (depth && !isWord(part,'t')) safe = false;
      }
    }
    if (drop.size) parent.children = parent.children.filter(node=>!drop.has(node));
  }
  visit(root);
  return removed;
}

function decorateStory(root,context,command) {
  const {paragraph}=getStoryParagraph(root,context,command.paragraph);
  if (['single','double','dashed','none'].includes(command.rule)) {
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
      const rule=wordElement(context,edge,[wordAttribute(context,'val',command.rule),wordAttribute(context,'sz','6'),
        wordAttribute(context,'space','2'),wordAttribute(context,'color','auto')]);
      insertWordPropertyChild(context,borders,rule);
    }
    if (!childOoxmlElements(borders).length) removeNode(pPr,borders);
  } else if (['left','center','right'].includes(command.tab)) {
    const tab=wordElement(context,'ptab',[wordAttribute(context,'alignment',command.tab),
      wordAttribute(context,'relativeTo','margin'),wordAttribute(context,'leader','none')]);
    paragraph.children.push(wordElement(context,'r',[],[tab]));
  } else if (['DATE','NUMPAGES'].includes(command.field)) {
    const instruction=command.field==='DATE'?' DATE \\@ "yyyy-MM-dd" ':' NUMPAGES ';
    if (!/^\d{4}-\d{2}-\d{2}$|^\d+$/u.test(command.result)) throw new Error('Invalid DOCX header field');
    paragraph.children.push(wordElement(context,'fldSimple',[wordAttribute(context,'instr',instruction)],
      [createRun(context,{text:command.result})]));
  } else throw new Error('Unknown DOCX header tool');
}

function positionPageNumber(root, context, alignment) {
  if (!['left','center','right'].includes(alignment)) throw new TypeError('Invalid DOCX page number alignment');
  // A separate line keeps any existing text, tab stops and manual numbers intact.
  let paragraph = childOoxmlElements(root).at(-1);
  if (!paragraph || !isWord(paragraph,'p') || childOoxmlElements(paragraph).some(n=>!isWord(n,'pPr'))) {
    paragraph = wordElement(context,'p');
    root.children.push(paragraph);
  }
  const properties = ensureWordChild(context,paragraph,'pPr',0);
  const current = directWordChild(properties,'jc');
  if (current) removeNode(properties,current);
  insertWordPropertyChild(context,properties,wordElement(context,'jc',[wordAttribute(context,'val',alignment)]));
  appendPageField(context, paragraph);
}

function insertPageNumber(root, context, index) {
  const { paragraph } = getStoryParagraph(root, context, index);
  appendPageField(context,paragraph);
}

function appendPageField(context, paragraph) {
  paragraph.children.push(wordElement(context, 'fldSimple', [wordAttribute(context, 'instr', ' PAGE ')], [
    createRun(context, { text: '1' }),
  ]));
}
