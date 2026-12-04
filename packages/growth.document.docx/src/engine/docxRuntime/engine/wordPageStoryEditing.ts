// @ts-nocheck
import { posix } from 'node:path';
import {
  OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { pageStoryParagraphs, pageStoryText } from '../wordPageStories.js';
import { wordWatermarkNodes } from '../wordWatermarks.js';
import { cleanUnusedWatermarkParts, updateWordHeaderWatermark, wordWatermarkRequest } from './wordWatermarkEditing.js';
import { ensureWordSettingsPart, openWordSettingsPart } from './wordDocumentEditor.part04.js';
import { createRun, existingNamespacePrefix, insertWordPropertyChild, stableNamespacePrefix } from './wordDocumentEditor.part06.js';
import {
  attribute, directWordChild, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship, ensureWordChild, isWord,
  nextWordStoryPartPath, relationshipPartPath, relationshipTargetById, removeNode, setElementText, wordAttribute, wordElement,
  wordRelationshipNamespace,
} from './wordDocumentEditor.part09.js';

const sectionPattern = /^word:section:(0|[1-9]\d*)$/u;
const storyTypes = new Set(['default', 'first', 'even']);
const storyKinds = new Set(['header', 'footer']);
const storyActions = new Set(['link', 'independent', 'setText', 'insertPageNumber', 'watermark']);
const settingsAfterEvenOdd = new Set([
  'bookFoldRevPrinting', 'bookFoldPrinting', 'bookFoldPrintingSheets', 'drawingGridHorizontalSpacing',
  'drawingGridVerticalSpacing', 'displayHorizontalDrawingGridEvery', 'displayVerticalDrawingGridEvery',
  'doNotUseMarginsForDrawingGridOrigin', 'drawingGridHorizontalOrigin', 'drawingGridVerticalOrigin',
  'doNotShadeFormData', 'noPunctuationKerning', 'characterSpacingControl', 'printTwoOnOne',
  'strictFirstAndLastChars', 'noLineBreaksAfter', 'noLineBreaksBefore', 'savePreviewPicture', 'doNotValidateAgainstSchema',
  'saveInvalidXml', 'ignoreMixedContent', 'alwaysShowPlaceholderText', 'doNotDemarcateInvalidXml', 'saveXmlDataOnly',
  'useXSLTWhenSaving', 'saveThroughXslt', 'showXMLTags', 'alwaysMergeEmptyNamespace', 'updateFields',
  'hdrShapeDefaults', 'footnotePr', 'endnotePr', 'compat', 'docVars', 'rsids', 'mathPr', 'attachedSchema',
  'themeFontLang', 'clrSchemeMapping', 'doNotIncludeSubdocsInStats', 'doNotAutoCompressPictures', 'forceUpgrade',
  'captions', 'readModeInkLockDown', 'smartTagType', 'schemaLibrary', 'shapeDefaults', 'doNotEmbedSmartTags',
  'decimalSymbol', 'listSeparator',
]);

export function writeWordPageStory(entries, documentPartPath, context, command) {
  if (command.action === 'oddEven') {
    setOddEven(entries, documentPartPath, context, command.enabled);
    return;
  }
  const index = Number(sectionPattern.exec(command.sectionId)?.[1]);
  const sections = pageStorySections(context);
  const section = sections[index];
  if (!section) throw new Error(`DOCX section does not exist: ${command.sectionId}`);
  if (command.action === 'firstPage') {
    setFirstPage(context, section, command.enabled);
    writeArchiveText(entries, documentPartPath, serializeOoxmlXml(context.document));
    return;
  }
  if (!storyActions.has(command.action) || !storyKinds.has(command.story) || !storyTypes.has(command.type)) {
    throw new TypeError('Invalid DOCX page story action');
  }
  const reference = storyReference(section, context, command.story, command.type);
  if (command.action === 'link') {
    if (index === 0) throw new Error('The first DOCX section has no preceding section');
    if (reference) {
      removeNode(section, reference);
      writeArchiveText(entries, documentPartPath, serializeOoxmlXml(context.document));
    }
    return;
  }
  if (command.action === 'independent' && reference) return;
  const effective = reference ?? sections.slice(0, index).reverse()
    .map(candidate => storyReference(candidate, context, command.story, command.type)).find(Boolean);
  const relatedPart = candidate => {
    const id = candidate && relationshipId(candidate, context);
    return id && relationshipTargetById(entries, documentPartPath, id);
  };
  const source = relatedPart(effective);
  if (effective && (!source || !entries.has(source))) throw new Error('DOCX page story part is missing');
  const rootName = command.story === 'header' ? 'hdr' : 'ftr';
  const doc = source ? parseOoxmlXml(readArchiveText(entries, source), source)
    : parseOoxmlXml(`<w:${rootName} xmlns:w="${context.wordNamespace}"><w:p/></w:${rootName}>`);
  const root = doc.children.find(node => node.kind === 'element');
  if (!root || root.name.localName !== rootName || root.name.namespaceUri !== context.wordNamespace) {
    throw new Error('Invalid DOCX page story part');
  }
  const storyContext = { ...context, root, wordPrefix: root.name.prefix || storyNamespacePrefix(root, 'w', context.wordNamespace) };
  ensureNamespace(root, storyContext.wordPrefix, context.wordNamespace);
  if (command.action === 'setText' && !setStoryText(root, storyContext, command)) return;
  if (command.action === 'insertPageNumber') insertPageNumber(root, storyContext, command.paragraph);
  const shared = source && sections.some(candidate => childOoxmlElements(candidate).some(ref => ref !== reference
    && (isWord(ref, 'headerReference') || isWord(ref, 'footerReference')) && relatedPart(ref) === source));
  let target = source;
  if (!reference || shared) {
    target = nextWordStoryPartPath(entries, documentPartPath, command.story);
    cloneStoryRelationships(entries, source, target);
    setStoryReference(entries, documentPartPath, context, section, reference, target, command.story, command.type);
    writeArchiveText(entries, documentPartPath, serializeOoxmlXml(context.document));
    ensureContentTypeOverride(entries, '/' + target, `application/vnd.openxmlformats-officedocument.wordprocessingml.${command.story}+xml`);
  }
  if (command.action === 'independent' && source) entries.set(target, entries.get(source).slice());
  else {
    const unused = command.action === 'watermark' ? updateWordHeaderWatermark(entries, target, storyContext, command.options) : [];
    if (!childOoxmlElements(root).length) root.children.push(wordElement(storyContext, 'p'));
    writeArchiveText(entries, target, serializeOoxmlXml(doc));
    if (unused.length) cleanUnusedWatermarkParts(entries, target, root, unused);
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
  if (!context.body.children.includes(sections.at(-1))) sections.push(ensureWordChild(context, context.body, 'sectPr'));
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
    return id && relationshipTargetById(entries,documentPartPath,id);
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
        if (!source || !entries.has(source)) continue;
        const root = parseOoxmlXml(readArchiveText(entries,source),source).children.find(node=>node.kind==='element');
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
    posix.relative(posix.dirname(documentPartPath), target));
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

function cloneStoryRelationships(entries, source, target) {
  if (!source) return;
  const sourceRels = relationshipPartPath(source);
  if (!entries.has(sourceRels)) return;
  const targetRels = relationshipPartPath(target);
  if (posix.dirname(source) === posix.dirname(target)) {
    entries.set(targetRels, entries.get(sourceRels).slice());
    return;
  }
  // The destination is normally word/. Preserve external links and resolve any source-directory-relative package links.
  const relations = parseOoxmlXml(readArchiveText(entries, sourceRels), sourceRels);
  const root = relations.children.find(node => node.kind === 'element');
  for (const rel of childOoxmlElements(root)) {
    if (rel.name.localName !== 'Relationship' || getOoxmlAttribute(rel, undefined, 'TargetMode') === 'External') continue;
    const current = getOoxmlAttribute(rel, undefined, 'Target');
    if (!current || current.startsWith('/')) continue;
    const absolute = posix.normalize(posix.join(posix.dirname(source), current));
    setOoxmlAttribute(rel, ooxmlName('', 'Target', ''), posix.relative(posix.dirname(target), absolute));
  }
  writeArchiveText(entries, targetRels, serializeOoxmlXml(relations));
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
  const prefix = settings.root.name.prefix || storyNamespacePrefix(settings.root, 'w', context.wordNamespace);
  ensureNamespace(settings.root, prefix, context.wordNamespace);
  const settingsContext = { ...context, wordPrefix: prefix };
  if (property) setOoxmlAttribute(property, wordAttribute(settingsContext, 'val', '').name, enabled ? '1' : '0');
  else if (enabled) {
    const after = settings.root.children.findIndex(child => child.kind === 'element'
      && (child.name.namespaceUri !== context.wordNamespace || settingsAfterEvenOdd.has(child.name.localName)));
    settings.root.children.splice(after < 0 ? settings.root.children.length : after, 0, wordElement(settingsContext, 'evenAndOddHeaders'));
  } else return;
  writeArchiveText(entries, settings.partPath, serializeOoxmlXml(settings.document));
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

function insertPageNumber(root, context, index) {
  const { paragraph } = getStoryParagraph(root, context, index);
  paragraph.children.push(wordElement(context, 'fldSimple', [wordAttribute(context, 'instr', ' PAGE ')], [
    createRun(context, { text: '1' }),
  ]));
}
