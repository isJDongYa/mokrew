// @ts-nocheck
import { posix as path } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { readArchiveText, readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import {
  cloneOoxmlNode, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml,
  setOoxmlAttribute, visitOoxmlElements,
} from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allocateRelationshipId, attribute, elementChildrenInNamespace, findParent, firstChildInNamespace,
  insertionPosition, relativeTarget, relationshipPart, removeNode, root,
} from '../presentation/editorXmlSupport.js';
import { inspectPptxPackage, pptxRelationshipsFor } from '../presentation/package.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { allocatePptxNativeId, PPTX_MAX_SLIDE_ID } from '../ast/nodeIdentity.js';
import { freezePptxTiming } from '../ast/timingModel.js';
import { projectPptxSlideDesign } from './slideLayout.js';
import { bindImportedPresentation } from './importBindings.js';

export const maxPptxSlideImportBytes = 20 * 1024 * 1024;
const MASTER_ID_START = 2_147_483_648;

export function pptxSlideImportBytes(dataBase64) {
  if (typeof dataBase64 !== 'string' || !dataBase64.length
      || dataBase64.length > Math.ceil(maxPptxSlideImportBytes / 3) * 4) {
    throw new TypeError('PPTX source must be a Base64 presentation of at most 20 MiB');
  }
  const input = Buffer.from(dataBase64, 'base64');
  if (input.toString('base64') !== dataBase64 || input.byteLength > maxPptxSlideImportBytes) {
    throw new TypeError('Invalid PPTX import data');
  }
  return input;
}

export function importPptxAstSlides(entries, previousAst, command) {
  const input = pptxSlideImportBytes(command.dataBase64);
  if (!['source', 'destination'].includes(command.theme)) throw new TypeError('PPTX import requires a theme choice');
  const source = readOoxmlArchive(input, { maxCompressedBytes: maxPptxSlideImportBytes });
  validatePptxPackageForSave(source);
  const from = inspectPptxPackage(source);
  const live = previousAst.presentation;
  const priorImports = previousAst.structuralEdits.filter(e => e.kind === 'presentation.importSlides');
  if (from.profile.conformance !== live.conformance) {
    throw new Error('PPTX slide import requires matching Strict or Transitional packages');
  }
  const slides = selectSlides(from.parts.slides, command.slideNumbers);
  const position = insertionPosition(command.position, live.slides.length);
  const anchorSlide = previousAst.presentation.slides[position - 1] ?? previousAst.presentation.slides[position];
  const useDestination = command.theme === 'destination';
  const destinationLayouts = previousAst.presentation.layouts;
  const preferred = destinationLayouts.filter(layout => layout.master?.partPath === anchorSlide?.master?.partPath);
  if (useDestination && !destinationLayouts.length) throw new Error('PPTX destination has no slide layout');

  const currentPart = live.partPath;
  const { presentationml, documentRelationships, relationshipAttributes } = from.profile;
  const mainRelationships = [
    ...(previousAst.source.relationshipSets.find(set => set.sourcePart === currentPart)?.relationships ?? []),
    ...priorImports.flatMap(e => e.relationships),
    ...[...live.slides, ...live.masters].map(item => ({ id: item.relationshipId })),
  ];
  const upsert = [];
  const imported = new Map();
  const importParts = new Map();
  const copyQueue = [];
  const offsets = new Map();
  const occupied = [
    ...previousAst.source.parts, ...live.slides, ...live.masters, ...live.layouts, ...live.themes,
    ...priorImports.flatMap(e => e.parts),
  ];
  const usedPaths = new Set([...occupied.map(item => item.partPath), ...previousAst.resourcePaths].map(partKey));
  const unselected = new Set(from.parts.slides.map(slide => slide.partPath));
  const notesMaster = live.notesMasters[0]?.partPath;
  const copiedMasters = new Set();
  const masterIds = new Set(live.masters.flatMap(master =>
    [master.id, ...master.layoutDeclarations.map(layout => layout.id)].map(Number)));
  const namedLayouts = new Map();
  const slideIds = new Set([...live.slides.map(slide => slide.id), ...previousAst.retiredIdentities.slides]);
  let nextMasterId = MASTER_ID_START;
  let importedNotesMaster;
  let legacyAuthorIds;
  let legacyAuthorImport;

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
    importParts.set(copied, {
      partPath: copied, sourcePart: part, contentType: ooxmlContentTypeForPart(from.packageModel.contentTypes, part),
      relationships: [],
    });
    return copied;
  }

  function addPresentationRelationship(kind, destination) {
    const id = allocateRelationshipId(mainRelationships);
    const relationship = { id, type: documentRelationships + '/' + kind, target: relativeTarget(currentPart, destination), targetMode: 'Internal', resolvedTarget: destination };
    mainRelationships.push(relationship);
    upsert.push(relationship);
    return id;
  }

  function layoutFor(part) {
    const known = namedLayouts.get(part);
    if (known) return known;
    if (command.preferExistingLayout === true && destinationLayouts.some(layout => layout.partPath === part)) return part;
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

  const declarations = slides.map(slide => {
    const id = allocatePptxNativeId(slideIds, 256, PPTX_MAX_SLIDE_ID);
    slideIds.add(id);
    const copied = reserve(slide.partPath);
    unselected.delete(slide.partPath);
    const relationshipId = addPresentationRelationship('slide', copied);
    return { id, relationshipId };
  });
  const insertedSlides = declarations.map(({ id }) => id);

  for (let index = 0; index < copyQueue.length; index++) {
    const part = copyQueue[index];
    const copied = imported.get(part);
    const omittedLinks = new Set();
    const omittedSlides = new Set();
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
        omittedSlides.add(relationship.id);
        continue;
      }
      let destination;
      if (kind === 'slideLayout' && useDestination) destination = layoutFor(target);
      else if (kind === 'notesMaster' && notesMaster) destination = notesMaster;
      else destination = reserve(target);
      if (kind === 'notesMaster' && !notesMaster) importedNotesMaster = destination;
      if (kind === 'slideMaster' && !useDestination) copiedMasters.add(destination);
      relationships.push({ ...relationship, target: relativeTarget(copied, destination) + suffix, resolvedTarget: destination + suffix });
    }
    const record = importParts.get(copied);
    record.relationships = relationships;
    const type = record.contentType;
    const isSlide = type?.endsWith('.slide+xml');
    const isLegacyComments = type?.endsWith('.comments+xml');
    if (omittedLinks.size || isLegacyComments || (useDestination && isSlide)) {
      const copiedDocument = load(source, part);
      if (omittedLinks.size) removeImportedLinks(copiedDocument, omittedLinks, omittedSlides, relationshipAttributes);
      if (useDestination && isSlide) useDestinationColorMapping(copiedDocument, from.profile);
      if (isLegacyComments) {
        legacyAuthorIds ??= importLegacyAuthors();
        for (const comment of elementChildrenInNamespace(root(copiedDocument), 'cm', presentationml)) {
          const previous = attribute(comment, 'authorId');
          if (legacyAuthorIds.has(previous)) setOoxmlAttribute(comment, ooxmlName('', 'authorId', ''), legacyAuthorIds.get(previous));
        }
      }
      record.syntax = copiedDocument;
    }
  }

  function importLegacyAuthors() {
    const sourcePart = from.parts.commentAuthors?.partPath;
    if (!sourcePart) return new Map();
    const existingPart = live.commentAuthors[0]?.partPath ?? mainRelationships.find(
      rel => rel.type?.endsWith('/commentAuthors'))?.resolvedTarget;
    const authorsPart = existingPart ?? reserve(sourcePart);
    const authors = load(source, sourcePart);
    const ids = new Map();
    if (!existingPart) {
      addPresentationRelationship('commentAuthors', authorsPart);
      return ids;
    }
    let next = Math.max(-1, ...live.commentAuthors.map(author => Number(author.id)).filter(Number.isSafeInteger)) + 1;
    const additions = [];
    for (const author of elementChildrenInNamespace(root(authors), 'cmAuthor', presentationml)) {
      const id = String(next++);
      const copy = cloneOoxmlNode(author);
      for (const declaration of root(authors).attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns)) {
        if (!copy.attributes.some(({ name }) => name.qualifiedName === declaration.name.qualifiedName)) copy.attributes.push(declaration);
      }
      setOoxmlAttribute(copy, ooxmlName('', 'id', ''), id);
      ids.set(attribute(author, 'id'), id);
      additions.push(freezePptxTiming(copy));
    }
    legacyAuthorImport = Object.freeze({ partPath: authorsPart, authors: Object.freeze(additions) });
    return ids;
  }

  const masters = [];
  for (const master of copiedMasters) {
    while (masterIds.has(nextMasterId)) nextMasterId++;
    if (nextMasterId > 4_294_967_295) throw new Error('PPTX has exhausted its available master IDs');
    const record = importParts.get(master);
    record.syntax ??= load(source, record.sourcePart);
    const layoutCount = renumberLayoutDeclarations(record.syntax, nextMasterId, masterIds, presentationml);
    masters.push({ id: nextMasterId, relationshipId: addPresentationRelationship('slideMaster', master) });
    nextMasterId += layoutCount + 1;
  }
  const notesMasterDeclaration = importedNotesMaster
    ? Object.freeze({ relationshipId: addPresentationRelationship('notesMaster', importedNotesMaster) }) : undefined;
  const edit = Object.freeze({
    kind: 'presentation.importSlides', position, presentationPart: currentPart, relationshipAttributes,
    slides: Object.freeze(declarations.map(Object.freeze)), masters: Object.freeze(masters.map(Object.freeze)),
    notesMaster: notesMasterDeclaration,
    relationships: Object.freeze(upsert.map(Object.freeze)),
    commentAuthors: legacyAuthorImport,
    parts: Object.freeze([...importParts.values()].map(({ partPath, sourcePart, contentType, syntax, relationships }) => Object.freeze({
      partPath, contentType, relationships: Object.freeze(relationships.map(Object.freeze)),
      ...(syntax ? { syntax: freezeDocument(syntax) } : { bytes: Buffer.from(source.get(sourcePart)).toString('base64') }),
    }))),
  });
  const owner = previousAst.presentation.sections.find(section => section.slideIds.includes(anchorSlide?.id));

  // Parse only the donor. Bind its selected slides and retained syntax directly
  // to allocated identities. No target entries are constructed or written here.
  const syntax = new Map([...importParts.values()].filter(part => part.syntax)
    .map(part => [part.sourcePart, part.syntax]));
  const donor = parsePptxPresentationAst(source, { ...from, parts: { ...from.parts,
    slides: slides.map((slide, index) => ({ ...slide, ...declarations[index] })),
  } }, new Set(insertedSlides), syntax);
  const imports = bindImportedPresentation(donor, edit, imported, legacyAuthorIds);
  if (useDestination) {
    imports.presentation.slides = imports.presentation.slides.map((page, i) => {
      const previous = slides[i].layout?.partPath;
      if (!previous) return page;
      const layout = destinationLayouts.find(item => item.partPath === layoutFor(previous));
      const master = live.masters.find(item => item.partPath === layout.master?.partPath);
      const themeSource = { ...page.themeSource, override: undefined, overridePart: undefined,
        useMasterMapping: true, mapping: undefined };
      const sourceSlide = donor.presentation.slides[i];
      const projected = projectPptxSlideDesign({ ...donor, presentation: live },
        { ...sourceSlide, themeSource }, layout, master,
        donor.presentation.layouts.find(item => item.partPath === previous),
        donor.presentation.masters.find(item => item.partPath === sourceSlide.master?.partPath), source);
      return { ...page, ...imports.rebind(projected.nextSlide), master: projected.nextSlide.master,
        layout: projected.nextSlide.layout, theme: projected.nextSlide.theme,
        inheritedElements: projected.nextSlide.inheritedElements };
    });
  }
  const slidesWithMeta = [...previousAst.presentation.slides];
  slidesWithMeta.splice(position, 0, ...imports.presentation.slides.map(slide =>
    Object.freeze({ ...slide, meta: createNodeMeta({ ...slide.meta, dirtyState: 'created' }) })));
  const sections = owner ? importSectionMembership(previousAst.presentation.sections, owner, slidesWithMeta, insertedSlides)
    : previousAst.presentation.sections;
  const structuralChanges = insertedSlides.map((id, index) => Object.freeze({
    kind: 'insert', nodeId: 'pptx:slide:' + id, parentNodeId: 'pptx:presentation:slides', position: position + index,
  }));
  const changedNodeIds = Object.freeze(['pptx:presentation:slides', ...structuralChanges.map(change => change.nodeId)]);
  const meta = createNodeMeta({ ...previousAst.meta, dirtyState: 'modified' });
  return {
    ast: Object.freeze({
      ...previousAst, meta,
      dirtyNodeIds: Object.freeze([...new Set([...previousAst.dirtyNodeIds, ...changedNodeIds, ...(owner ? ['pptx:presentation:sections'] : [])])]),
      slideOrderDirty: true,
      structuralEdits: Object.freeze([...previousAst.structuralEdits, edit]),
      ...importResources(previousAst, imports, edit.parts),
      presentation: Object.freeze({
        ...appendPresentationParts(previousAst.presentation, imports.presentation),
        meta, sections, slides: Object.freeze(slidesWithMeta), slideCount: slidesWithMeta.length,
      }),
    }),
    result: Object.freeze({
      changed: true, changedNodeIds,
      structuralChanges: Object.freeze(structuralChanges),
      inverse: Object.freeze({ kind: 'document.batch', commands: Object.freeze(insertedSlides.map(slideId => ({ kind: 'presentation.deleteSlide', slideId }))) }),
    }),
  };
}

function freezeDocument(document) {
  return Object.freeze({ ...document, ...(document.declaration ? { declaration: Object.freeze(document.declaration) } : {}),
    children: Object.freeze(document.children.map(freezePptxTiming)) });
}

function importSectionMembership(sections, owner, slides, inserted) {
  const membership = new Set([...owner.slideIds, ...inserted]);
  return Object.freeze(sections.map(section => section === owner
    ? Object.freeze({ ...section, slideIds: Object.freeze(slides.map(slide => slide.id).filter(id => membership.has(id))) }) : section));
}

function appendUnique(existing, imported, key) {
  const known = new Set(existing.map(item => item[key]));
  const additions = imported.filter(item => !known.has(item[key]));
  return additions.length ? Object.freeze([...existing, ...additions]) : existing;
}

function appendPresentationParts(current, imported) {
  return {
    ...current,
    masters: appendUnique(current.masters, imported.masters, 'partPath'),
    layouts: appendUnique(current.layouts, imported.layouts, 'partPath'),
    notesMasters: appendUnique(current.notesMasters, imported.notesMasters, 'partPath'),
    themes: appendUnique(current.themes, imported.themes, 'partPath'),
    commentAuthors: appendUnique(current.commentAuthors, imported.commentAuthors, 'id'),
    modernCommentAuthors: appendUnique(current.modernCommentAuthors, imported.modernCommentAuthors, 'id'),
    tableStyles: imported.tableStyles && current.tableStyles ? Object.freeze({ ...current.tableStyles,
      themes: Object.freeze({ ...imported.tableStyles.themes, ...current.tableStyles.themes }) }) : current.tableStyles ?? imported.tableStyles,
  };
}

function importResources(current, imported, parts) {
  const previewPaths = new Set(imported.resourcePaths);
  const assets = parts.filter(part => part.bytes !== undefined && previewPaths.has(part.partPath));
  return {
    resourcePaths: Object.freeze([...new Set([...current.resourcePaths, ...imported.resourcePaths])].sort()),
    resourceMimeTypes: Object.freeze({ ...imported.resourceMimeTypes, ...current.resourceMimeTypes }),
    importedRelationships: Object.freeze({ ...current.importedRelationships,
      ...Object.fromEntries(parts.map(part => [part.partPath, part.relationships])) }),
    importedSlideAssets: Object.freeze({ ...current.importedSlideAssets,
      ...Object.fromEntries(assets.map(part => [part.partPath, Object.freeze({ dataBase64: part.bytes })])) }),
    drawingWrappers: Object.freeze({ ...current.drawingWrappers, ...imported.drawingWrappers }),
    authoredShapeIdsBySlide: Object.freeze({ ...current.authoredShapeIdsBySlide, ...imported.authoredShapeIdsBySlide }),
    authoredGroupShapeIdsBySlide: Object.freeze({ ...current.authoredGroupShapeIdsBySlide, ...imported.authoredGroupShapeIdsBySlide }),
    textBodiesBySlide: Object.freeze({ ...current.textBodiesBySlide, ...imported.textBodiesBySlide }),
    authoredTypefaces: Object.freeze([...new Set([...current.authoredTypefaces, ...imported.authoredTypefaces])]),
    textInheritance: Object.freeze({ ...current.textInheritance,
      parts: Object.freeze({ ...imported.textInheritance?.parts, ...current.textInheritance?.parts }) }),
    mediaSourcesBySlide: Object.freeze({ ...current.mediaSourcesBySlide, ...imported.mediaSourcesBySlide }),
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

function removeImportedLinks(document, ids, slideIds, namespace) {
  const remove = [];
  visitOoxmlElements(document, node => {
    const omitted = node.attributes.filter(({ name, value }) => name.namespaceUri === namespace && ids.has(value));
    if (!omitted.length) return;
    if (['hlinkClick', 'hlinkHover', 'hlinkMouseOver'].includes(node.name.localName)) {
      if (!omitted.some(({ value }) => slideIds.has(value))) {
        remove.push(node);
        return;
      }
      setOoxmlAttribute(node, ooxmlName('', 'action', ''), 'ppaction://hlinksldjump');
    }
    for (const { name } of omitted) setOoxmlAttribute(node, name, undefined);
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

function renumberLayoutDeclarations(document, start, usedIds, namespace) {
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
  return id - start;
}
