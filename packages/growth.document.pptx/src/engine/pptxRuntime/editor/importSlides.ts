// @ts-nocheck
import { posix as path } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { readArchiveText, readOoxmlArchive, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml,
  serializeOoxmlXml, setOoxmlAttribute, visitOoxmlElements,
} from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allocateRelationshipId, attribute, elementChildrenInNamespace, findParent, firstChildInNamespace, insertBeforeNamedChildren,
  insertElementAt, insertionPosition, relativeTarget, relationshipPart, removeNode, root,
} from '../presentation/editorXmlSupport.js';
import { applyPptxShowOrganizationEdit } from '../presentation/editorPresentationSettings.js';
import { inspectPptxPackage, pptxRelationshipsFor } from '../presentation/package.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

const MAX_SOURCE_BYTES = 20 * 1024 * 1024;
const MASTER_ID_START = 2_147_483_648;

export function importPptxAstSlides(entries, previousAst, command) {
  if (typeof command.dataBase64 !== 'string' || !command.dataBase64.length
      || command.dataBase64.length > Math.ceil(MAX_SOURCE_BYTES / 3) * 4) {
    throw new TypeError('PPTX source must be a Base64 presentation of at most 20 MiB');
  }
  if (!['source', 'destination'].includes(command.theme)) throw new TypeError('PPTX import requires a theme choice');
  const input = Buffer.from(command.dataBase64, 'base64');
  if (input.toString('base64') !== command.dataBase64 || input.byteLength > MAX_SOURCE_BYTES) {
    throw new TypeError('Invalid PPTX import data');
  }
  const source = readOoxmlArchive(input, { maxCompressedBytes: MAX_SOURCE_BYTES });
  validatePptxPackageForSave(source);
  const from = inspectPptxPackage(source);
  const into = inspectPptxPackage(entries);
  if (from.profile.conformance !== into.profile.conformance) {
    throw new Error('PPTX slide import requires matching Strict or Transitional packages');
  }
  const slides = selectSlides(from.parts.slides, command.slideNumbers);
  const position = insertionPosition(command.position, into.parts.slides.length);
  const anchorSlide = previousAst.presentation.slides[position - 1] ?? previousAst.presentation.slides[position];
  const useDestination = command.theme === 'destination';
  const destinationLayouts = previousAst.presentation.layouts;
  const preferred = destinationLayouts.filter(layout => layout.master?.partPath === anchorSlide?.master?.partPath);
  if (useDestination && !destinationLayouts.length) throw new Error('PPTX destination has no slide layout');

  const newEntries = new Map(entries);
  const currentPart = into.parts.presentation;
  const { presentationml, documentRelationships, relationshipAttributes } = into.profile;
  const document = load(entries, currentPart);
  const presentation = root(document);
  const mainRelationships = [...pptxRelationshipsFor(into.packageModel, currentPart)];
  const upsert = [];
  const imported = new Map();
  const copyQueue = [];
  const offsets = new Map();
  const contentTypes = {};
  const usedPaths = new Set([...entries.keys()].map(partKey));
  const unselected = new Set(from.parts.slides.map(slide => slide.partPath));
  const notesMaster = into.parts.notesMasters[0]?.partPath;
  const copiedMasters = new Set();
  const masterIds = new Set(elementChildrenInNamespace(
    firstChildInNamespace(presentation, 'sldMasterIdLst', presentationml), 'sldMasterId', presentationml,
  ).map(node => Number(getOoxmlAttribute(node, '', 'id'))));
  if (!useDestination) for (const { partPath } of into.parts.slideMasters) {
    const list = firstChildInNamespace(root(load(entries, partPath)), 'sldLayoutIdLst', presentationml);
    for (const layout of elementChildrenInNamespace(list, 'sldLayoutId', presentationml)) masterIds.add(Number(getOoxmlAttribute(layout, '', 'id')));
  }
  const namedLayouts = new Map();
  const slideIds = new Set(into.parts.slides.map(slide => Number(slide.id)).filter(Number.isSafeInteger));
  let nextSlideId = Math.max(255, ...slideIds);
  let nextMasterId = MASTER_ID_START;
  let importedNotesMaster;
  let legacyAuthorIds;

  function reserve(part) {
    const existing = imported.get(part);
    if (existing) return existing;
    if (part === from.parts.presentation || !source.has(part)) throw new Error('Invalid PPTX import dependency: ' + part);
    const extension = path.extname(part);
    const stem = path.join(path.dirname(part), path.basename(part, extension) + '-import');
    let count = offsets.get(stem) ?? 1;
    let copied;
    do { copied = stem + count++ + extension } while (usedPaths.has(partKey(copied)) || usedPaths.has(partKey(relationshipPart(copied))));
    offsets.set(stem, count);
    usedPaths.add(partKey(copied));
    usedPaths.add(partKey(relationshipPart(copied)));
    imported.set(part, copied);
    copyQueue.push(part);
    contentTypes[copied] = ooxmlContentTypeForPart(from.packageModel.contentTypes, part);
    newEntries.set(copied, new Uint8Array(source.get(part)));
    return copied;
  }

  function addPresentationRelationship(kind, destination) {
    const id = allocateRelationshipId(mainRelationships);
    const relationship = { id, type: documentRelationships + '/' + kind, target: relativeTarget(currentPart, destination), targetMode: 'Internal' };
    mainRelationships.push(relationship);
    upsert.push(relationship);
    return id;
  }

  function addDeclaration(list, name, relationshipId, id) {
    const prefix = list.name.prefix === 'r' ? 'rel' : 'r';
    return ooxmlElement(ooxmlName(list.name.prefix, name, presentationml), [
      { name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: relationshipAttributes },
      ...(id === undefined ? [] : [{ name: ooxmlName('', 'id', ''), value: String(id) }]),
      { name: ooxmlName(prefix, 'id', relationshipAttributes), value: relationshipId },
    ]);
  }

  function presentationList(name, before) {
    let list = firstChildInNamespace(presentation, name, presentationml);
    if (!list) {
      list = ooxmlElement(ooxmlName(presentation.name.prefix, name, presentationml));
      insertBeforeNamedChildren(presentation, list, before);
    }
    return list;
  }

  function layoutFor(part) {
    const known = namedLayouts.get(part);
    if (known) return known;
    const sourceRoot = root(load(source, part));
    const name = attribute(firstChildInNamespace(sourceRoot, 'cSld', presentationml), 'name')?.toLocaleLowerCase();
    const type = attribute(sourceRoot, 'type') ?? 'cust';
    const candidates = preferred.length ? preferred : destinationLayouts;
    const fallback = preferred.find(layout => layout.partPath === anchorSlide?.layout?.partPath) ?? candidates[0];
    const match = candidates.find(layout => name && layout.name?.toLocaleLowerCase() === name && layout.type === type)
      ?? candidates.find(layout => layout.type === type) ?? candidates.find(layout => name && layout.name?.toLocaleLowerCase() === name) ?? fallback;
    namedLayouts.set(part, match.partPath);
    return match.partPath;
  }

  const slideList = presentationList('sldIdLst', ['sldSz', 'notesSz', 'smartTags', 'embeddedFontLst', 'custShowLst', 'photoAlbum', 'custDataLst', 'kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst']);
  const insertedSlides = slides.map((slide, index) => {
    do { nextSlideId = nextSlideId >= MASTER_ID_START - 1 ? 256 : nextSlideId + 1 } while (slideIds.has(nextSlideId));
    slideIds.add(nextSlideId);
    const copied = reserve(slide.partPath);
    unselected.delete(slide.partPath);
    const relationshipId = addPresentationRelationship('slide', copied);
    const id = String(nextSlideId);
    insertElementAt(slideList, 'sldId', position + index, addDeclaration(slideList, 'sldId', relationshipId, id));
    return id;
  });

  for (let index = 0; index < copyQueue.length; index++) {
    const part = copyQueue[index];
    const copied = imported.get(part);
    const omittedLinks = new Set();
    const relationships = [];
    for (const relationship of pptxRelationshipsFor(from.packageModel, part)) {
      if (relationship.targetMode === 'External') {
        relationships.push(relationship);
        continue;
      }
      const target = relationship.resolvedTarget.replace(/[?#].*$/u, '');
      const suffix = relationship.resolvedTarget.slice(target.length);
      const kind = relationship.type.split('/').at(-1);
      if (kind === 'themeOverride' && useDestination) {
        omittedLinks.add(relationship.id);
        continue;
      }
      if (unselected.has(target)) {
        omittedLinks.add(relationship.id);
        continue;
      }
      let destination;
      if (kind === 'slideLayout' && useDestination) destination = layoutFor(target);
      else if (kind === 'notesMaster' && notesMaster) destination = notesMaster;
      else destination = reserve(target);
      if (kind === 'notesMaster' && !notesMaster) importedNotesMaster = destination;
      if (kind === 'slideMaster' && !useDestination) copiedMasters.add(destination);
      relationships.push({ ...relationship, target: relativeTarget(copied, destination) + suffix });
    }
    if (relationships.length) updateOoxmlRelationships(newEntries, copied, { upsert: relationships });
    const type = contentTypes[copied];
    const isSlide = type?.endsWith('.slide+xml');
    const isLegacyComments = type?.endsWith('.comments+xml');
    if (omittedLinks.size || isLegacyComments || (useDestination && isSlide)) {
      const copiedDocument = load(newEntries, copied);
      if (omittedLinks.size) removeImportedLinks(copiedDocument, omittedLinks, relationshipAttributes);
      if (useDestination && isSlide) useDestinationColorMapping(copiedDocument, into.profile);
      if (isLegacyComments) {
        legacyAuthorIds ??= importLegacyAuthors();
        for (const comment of elementChildrenInNamespace(root(copiedDocument), 'cm', presentationml)) {
          const previous = attribute(comment, 'authorId');
          if (legacyAuthorIds.has(previous)) setOoxmlAttribute(comment, ooxmlName('', 'authorId', ''), legacyAuthorIds.get(previous));
        }
      }
      writeArchiveText(newEntries, copied, serializeOoxmlXml(copiedDocument));
    }
  }

  function importLegacyAuthors() {
    const sourcePart = from.parts.commentAuthors?.partPath;
    if (!sourcePart) return new Map();
    const existingPart = into.parts.commentAuthors?.partPath;
    const authorsPart = existingPart ?? reserve(sourcePart);
    const authors = load(source, sourcePart);
    const ids = new Map();
    if (!existingPart) {
      addPresentationRelationship('commentAuthors', authorsPart);
      return ids;
    }
    const target = load(newEntries, authorsPart);
    const targetRoot = root(target);
    const authored = elementChildrenInNamespace(targetRoot, 'cmAuthor', presentationml);
    let next = Math.max(-1, ...authored.map(author => Number(attribute(author, 'id'))).filter(Number.isSafeInteger)) + 1;
    for (const author of elementChildrenInNamespace(root(authors), 'cmAuthor', presentationml)) {
      const id = String(next++);
      const copy = cloneOoxmlNode(author);
      for (const declaration of root(authors).attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns)) {
        if (!copy.attributes.some(({ name }) => name.qualifiedName === declaration.name.qualifiedName)) copy.attributes.push(declaration);
      }
      setOoxmlAttribute(copy, ooxmlName('', 'id', ''), id);
      ids.set(attribute(author, 'id'), id);
      insertBeforeNamedChildren(targetRoot, copy, ['extLst']);
    }
    writeArchiveText(newEntries, authorsPart, serializeOoxmlXml(target));
    return ids;
  }

  if (copiedMasters.size) {
    const masters = presentationList('sldMasterIdLst', ['notesMasterIdLst', 'handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz']);
    for (const master of copiedMasters) {
      while (masterIds.has(nextMasterId)) nextMasterId++;
      if (nextMasterId > 4_294_967_295) throw new Error('PPTX has exhausted its available master IDs');
      const layoutCount = renumberLayoutDeclarations(newEntries, master, nextMasterId, masterIds, presentationml);
      masters.children.push(addDeclaration(masters, 'sldMasterId', addPresentationRelationship('slideMaster', master), nextMasterId));
      nextMasterId += layoutCount + 1;
    }
  }
  if (importedNotesMaster) {
    const notesMasters = presentationList('notesMasterIdLst', ['handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz']);
    notesMasters.children.push(addDeclaration(notesMasters, 'notesMasterId', addPresentationRelationship('notesMaster', importedNotesMaster)));
  }
  updateOoxmlContentTypes(newEntries, { overrides: contentTypes });
  updateOoxmlRelationships(newEntries, currentPart, { upsert });
  writeArchiveText(newEntries, currentPart, serializeOoxmlXml(document));
  const owner = previousAst.presentation.sections.find(section => section.slideIds.includes(anchorSlide?.id));
  if (owner) {
    const members = new Set([...owner.slideIds, ...insertedSlides]);
    const order = previousAst.presentation.slides.map(slide => slide.id);
    order.splice(position, 0, ...insertedSlides);
    applyPptxShowOrganizationEdit(newEntries, { kind: 'presentation.writeSectionRoster',
      sections: previousAst.presentation.sections.map(section => section === owner
        ? { ...owner, slideIds: order.filter(id => members.has(id)) } : section),
    });
  }
  validatePptxPackageForSave(newEntries);
  const next = parsePptxPresentationAst(newEntries);
  const meta = createNodeMeta({ ...next.meta, dirtyState: 'modified' });
  const newSlideIds = new Set(insertedSlides);
  const slidesWithMeta = next.presentation.slides.map(slide => newSlideIds.has(slide.id)
    ? Object.freeze({ ...slide, meta: createNodeMeta({ ...slide.meta, dirtyState: 'created' }) }) : slide);
  const structuralChanges = insertedSlides.map((id, index) => Object.freeze({
    kind: 'insert', nodeId: 'pptx:slide:' + id, parentNodeId: 'pptx:presentation:slides', position: position + index,
  }));
  const changedNodeIds = Object.freeze(['pptx:presentation:slides', ...structuralChanges.map(change => change.nodeId)]);
  return {
    entries: newEntries,
    ast: Object.freeze({
      ...next, meta, dirtyNodeIds: changedNodeIds,
      presentation: Object.freeze({ ...next.presentation, meta, slides: Object.freeze(slidesWithMeta) }),
    }),
    result: Object.freeze({
      changed: true, changedNodeIds,
      changedParts: Object.freeze([...newEntries].flatMap(([part, bytes]) => entries.get(part) === bytes ? [] : [part])),
      structuralChanges: Object.freeze(structuralChanges),
      inverse: Object.freeze({ kind: 'document.batch', commands: Object.freeze(insertedSlides.map(slideId => ({ kind: 'presentation.deleteSlide', slideId }))) }),
    }),
  };
}

function load(entries, part) {
  return parseOoxmlXml(readArchiveText(entries, part), part);
}

function partKey(part) {
  return decodeURIComponent(part).normalize('NFC').toLocaleLowerCase('en-US');
}

function selectSlides(slides, numbers) {
  if (!slides.length) throw new Error('PPTX source has no slides');
  if (numbers === undefined) return slides;
  if (!Array.isArray(numbers) || !numbers.length || numbers.some(page => !Number.isSafeInteger(page) || page < 1 || page > slides.length)
      || new Set(numbers).size !== numbers.length) {
    throw new RangeError('PPTX import slide numbers must be unique and within the source presentation');
  }
  return numbers.map(page => slides[page - 1]);
}

function removeImportedLinks(document, ids, namespace) {
  const remove = [];
  visitOoxmlElements(document, node => {
    if (!node.attributes.some(({ name, value }) => name.namespaceUri === namespace && ids.has(value))) return;
    if (['hlinkClick', 'hlinkHover', 'hlinkMouseOver'].includes(node.name.localName)) remove.push(node);
    else for (const { name, value } of [...node.attributes]) {
      if (name.namespaceUri === namespace && ids.has(value)) setOoxmlAttribute(node, name, undefined);
    }
  });
  for (const node of remove) {
    const parent = findParent(document, node);
    if (parent) removeNode(parent, node);
  }
}

function useDestinationColorMapping(document, profile) {
  const mapping = firstChildInNamespace(root(document), 'clrMapOvr', profile.presentationml);
  const direct = firstChildInNamespace(mapping, 'overrideClrMapping', profile.drawingml);
  if (direct) {
    const index = mapping.children.indexOf(direct);
    mapping.children.splice(index, 1, ooxmlElement(ooxmlName(direct.name.prefix, 'masterClrMapping', profile.drawingml),
      direct.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns)));
  }
}

function renumberLayoutDeclarations(entries, master, start, usedIds, namespace) {
  const document = load(entries, master);
  const layoutList = firstChildInNamespace(root(document), 'sldLayoutIdLst', namespace);
  const layouts = elementChildrenInNamespace(layoutList, 'sldLayoutId', namespace);
  let id = start;
  usedIds.add(start);
  for (const layout of layouts) {
    do { id++ } while (usedIds.has(id));
    if (id > 4_294_967_295) throw new Error('PPTX has exhausted its available layout IDs');
    usedIds.add(id);
    setOoxmlAttribute(layout, ooxmlName('', 'id', ''), String(id));
  }
  if (layouts.length) writeArchiveText(entries, master, serializeOoxmlXml(document));
  return id - start;
}
