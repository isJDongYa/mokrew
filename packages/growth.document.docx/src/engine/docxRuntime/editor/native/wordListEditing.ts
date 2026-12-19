// @ts-nocheck
import { newWordPart } from '../../ast/wordNodes.js';
import path from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlName, parseOoxmlXml, serializeOoxmlXml,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, findRelatedWordPart } from './wordDocumentEditor.part03.js';
import { requireParagraph } from './wordDocumentEditor.part04.js';
import { createListAbstract, nextNumericId } from './wordDocumentEditor.part05.js';
import { directWordChild, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship, ensureWordChild,
  isWord, removeDirectWordChild, wordAttribute, wordElement, wordValElement } from './wordDocumentEditor.part09.js';

const beforeNumbering = new Set(['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl']);

export function writeWordListEdits(context, command) {
  if (!context.root.name.prefix) ensureNamespace(context.root, context.wordPrefix, context.wordNamespace);
  const newId = command.create ? appendNumberingInstance(context, command.create) : undefined;
  const continuations = (command.continuations ?? []).map(item => appendNumberingInstance(context, item));
  for (const edit of command.edits) {
    const paragraph = requireParagraph(context, edit.paragraphId);
    const properties = ensureWordChild(context, paragraph, 'pPr', 0);
    const styleId = edit.continuation === undefined && (edit.styleId || command.create?.levels?.[edit.level]?.styleId);
    if (styleId) setOoxmlAttribute(ensureWordChild(context,properties,'pStyle',0),ooxmlName(context.wordPrefix,'val',context.wordNamespace),styleId);
    let numbering = directWordChild(properties, 'numPr');
    if (!numbering) {
      const position = properties.children.findIndex(node => node.kind === 'element' && !beforeNumbering.has(node.name.localName));
      numbering = ensureWordChild(context, properties, 'numPr', position === -1 ? undefined : position);
    }
    const id = edit.continuation !== undefined ? continuations[edit.continuation] : edit.numberingId ?? newId;
    if (id === '0') removeDirectWordChild(numbering, 'ilvl');
    else {
      const level = ensureWordChild(context, numbering, 'ilvl', 0);
      const attribute = ooxmlName(context.wordPrefix, 'val', context.wordNamespace);
      setOoxmlAttribute(level, attribute, String(edit.level));
    }
    const instance = ensureWordChild(context, numbering, 'numId', id === '0' ? 0 : 1);
    setOoxmlAttribute(instance, ooxmlName(context.wordPrefix, 'val', context.wordNamespace), id);
  }
}

function appendNumberingInstance(context, create) {
  const { entries, partPath, wordNamespace, partChanges } = context;
  const folder = path.posix.dirname(partPath);
  const conventional = path.posix.join(folder, 'numbering.xml');
  const relation = partChanges ? partChanges.definitionPart('numbering', conventional)
    : findRelatedWordPart(entries, partPath, /\/numbering$/u);
  const target = relation ?? conventional;
  const existing = entries.has(target);
  const document = existing && partChanges ? partChanges.read(target)
    : existing ? parseOoxmlXml(readArchiveText(entries, target), target) : newWordPart(wordNamespace, 'numbering');
  const root = childOoxmlElements(document).find(node => isWord(node, 'numbering'));
  if (!root) throw new Error('Invalid DOCX numbering definitions part');
  const part = { ...context, root, wordPrefix: root.name.prefix || 'w' };
  if (!root.name.prefix) ensureNamespace(root, part.wordPrefix, wordNamespace);
  const items = childOoxmlElements(root);
  const abstractIds = new Set(items.filter(node => isWord(node, 'abstractNum')).map(node => getOoxmlAttribute(node, wordNamespace, 'abstractNumId')));
  const instances = new Map(items.filter(node => isWord(node, 'num')).map(node => [getOoxmlAttribute(node, wordNamespace, 'numId'), node]));
  const id = nextNumericId(new Set(instances.keys()), 1);
  let instance;
  if (create.source !== undefined) {
    const previous = instances.get(create.source);
    if (!previous) throw new Error('DOCX numbering instance could not be found');
    instance = cloneOoxmlNode(previous);
    setOoxmlAttribute(instance, ooxmlName(part.wordPrefix, 'numId', wordNamespace), id);
    const overrides = childOoxmlElements(instance).filter(node => isWord(node, 'lvlOverride'));
    const starts = create.starts ?? { [create.level]: create.start };
    for (const [level, start] of Object.entries(starts)) {
      let override = overrides.find(node => getOoxmlAttribute(node, wordNamespace, 'ilvl') === level);
      if (!override) {
        override = wordElement(part, 'lvlOverride', [wordAttribute(part, 'ilvl', level)]);
        instance.children.push(override);
      }
      const starter = ensureWordChild(part, override, 'startOverride', 0);
      setOoxmlAttribute(starter, ooxmlName(part.wordPrefix, 'val', wordNamespace), String(start));
    }
  } else {
    const abstractId = nextNumericId(abstractIds, 0);
    const abstract = createListAbstract(part, abstractId, create.listType, create.levels);
    const following = root.children.findIndex(node => node.kind === 'element' && (isWord(node, 'num') || isWord(node, 'numIdMac')));
    root.children.splice(following === -1 ? root.children.length : following, 0, abstract);
    instance = wordElement(part, 'num', [wordAttribute(part, 'numId', id)], [wordValElement(part, 'abstractNumId', abstractId)]);
  }
  const last = root.children.findIndex(node => node.kind === 'element' && isWord(node, 'numIdMac'));
  root.children.splice(last === -1 ? root.children.length : last, 0, instance);
  if (!relation) {
    const base = wordNamespace === OOXML_NAMESPACE.strictWordprocessingml ? 'http://purl.oclc.org/ooxml/officeDocument/relationships'
      : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    ensurePartRelationship(entries, partPath, base + '/numbering', path.posix.relative(folder, target), undefined, partChanges);
  }
  if (!relation || !existing) ensureContentTypeOverride(entries, '/' + target, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml', partChanges);
  if (partChanges) partChanges.write(target, document);
  else writeArchiveText(entries, target, serializeOoxmlXml(document));
  return id;
}
