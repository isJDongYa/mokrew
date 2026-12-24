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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { PresentationSnapshot, PresentationEdit, PresentationNamespaces, PresentationSlide } from '../presentationTypes.js';
import type { OoxmlPackageRelationship, OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { posix as path } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { readArchiveText, readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allocateRelationshipId, attribute, elementChildrenInNamespace, firstChildInNamespace,
  insertionPosition, relativeTarget, relationshipPart, root,
} from '../presentation/editorXmlSupport.js';
import { inspectPptxPackage, pptxRelationshipsFor } from '../presentation/package.js';
import { rebindPptxModernCommentPart } from '../presentation/modernCommentCopies.js';
import {
  PPTX_MODERN_COMMENTS_CONTENT_TYPE, PPTX_MODERN_AUTHORS_RELATIONSHIP, PPTX_MODERN_COMMENTS_RELATIONSHIP,
  PPTX_MODERN_COMMENTS_NAMESPACE,
} from '../presentation/modernComments.js';
import { removeImportedLinks } from '../presentation/selectionLinks.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { allocatePptxNativeId, PPTX_MAX_SLIDE_ID } from '../ast/nodeIdentity.js';
import { freezePptxTiming } from '../ast/timingModel.js';
import { projectPptxSlideDesign } from './slideLayout.js';
import { pptxLayoutMatches } from '../ast/layoutMatch.js';
import { importCustomXml } from './customXml.js';
import { bindImportedPresentation } from './importBindings.js';

export const maxPptxSlideImportBytes = 20 * 1024 * 1024;
const MASTER_ID_START = 2_147_483_648;

export function pptxSlideImportBytes(dataBase64: string | undefined) {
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

export type ImportPart = {
  partPath: string; contentType?: string; syntax?: OoxmlXmlDocument; bytes?: string;
  relationships: readonly OoxmlPackageRelationship[];
};
type Deck = PresentationSnapshot['presentation'];
type Section = Deck['sections'][number];
type Bound = ReturnType<typeof bindImportedPresentation>;

export function importPptxAstSlides(entries: OoxmlArchiveEntries, previousAst: PresentationSnapshot, command: PresentationEdit, selected?: { parts: readonly [string,string][] }) {
  if (!command.theme || !['source', 'destination'].includes(command.theme)) throw new TypeError('PPTX import requires a theme choice');
  const source = selected ? new Map(selected.parts.map(([path, data]) => [path, Buffer.from(data, 'base64')]))
    : readOoxmlArchive(pptxSlideImportBytes(command.dataBase64), { packIri: true, maxCompressedBytes: maxPptxSlideImportBytes });
  validatePptxPackageForSave(source);
  const from = inspectPptxPackage(source);
  const live = previousAst.presentation;
  const priorImports = previousAst.structuralEdits.filter((e) => e.kind === 'presentation.importSlides');
  if (from.profile.conformance !== live.conformance) {
    throw new Error('PPTX slide import requires matching Strict or Transitional packages');
  }
  const designOnly = command.mastersOnly === true;
  if (command.mastersOnly !== undefined && typeof command.mastersOnly !== 'boolean') {
    throw new TypeError('PPTX mastersOnly must be a boolean');
  }
  if (designOnly && (selected || command.slideNumbers !== undefined || command.theme !== 'source')) {
    throw new TypeError('PPTX master import only accepts a complete source design');
  }
  const slides = designOnly ? [] : selectSlides(from.parts.slides, command.slideNumbers);
  const position = insertionPosition(command.position, live.slides.length);
  const anchorSlide = previousAst.presentation.slides[position - 1] ?? previousAst.presentation.slides[position];
  const useDestination = command.theme === 'destination';
  const destinationLayouts = previousAst.presentation.layouts;
  if (useDestination && !destinationLayouts.length) throw new Error('PPTX destination has no slide layout');

  const currentPart = live.partPath;
  const { presentationml, documentRelationships, relationshipAttributes } = from.profile;
  const mainRelationships: {id:string;type?:string;resolvedTarget?:string}[] = [
    ...(previousAst.source.relationshipSets.find((set) => set.sourcePart === currentPart)?.relationships ?? []),
    ...priorImports.flatMap(e => e.relationships ?? []),
    ...[...live.slides, ...live.masters].flatMap(item => item.relationshipId ? [{ id: item.relationshipId }] : []),
  ];
  const upsert: OoxmlPackageRelationship[] = [];
  const imported = new Map<string,string>();
  const importParts = new Map<string, ImportPart & {sourcePart:string}>();
  const copyQueue: string[] = [];
  const offsets = new Map<string,number>();
  const occupied = [
    ...previousAst.source.parts, ...live.slides, ...live.masters, ...live.layouts, ...live.themes,
    ...priorImports.flatMap(e => e.parts ?? []),
  ];
  const usedPaths = new Set([...occupied.map(item => typeof item === 'string' ? item : item.partPath), ...previousAst.resourcePaths].flatMap(part => part ? [partKey(part)] : []));
  const unselected = new Set(from.parts.slides.map((slide) => slide.partPath));
  const notesMaster = live.notesMasters[0]?.partPath;
  const copiedMasters = new Set<string>();
  const masterIds = new Set(live.masters.flatMap((master) =>
    [master.id, ...master.layoutDeclarations.map((layout) => layout.id)].map(Number)));
  const deferredLayouts: { link: { id: string; type: string; target: string; resolvedTarget: string;
    targetMode: 'Internal' | 'External' }; copied: string; target: string; suffix: string }[] = [];
  const slideIds = new Set([...live.slides.map((slide: PresentationSlide) => slide.id), ...previousAst.retiredIdentities.slides]);
  let nextMasterId = MASTER_ID_START;
  let importedNotesMaster: string | undefined;
  let legacyAuthorIds: Map<string | undefined, string>;
  let legacyRoster: OoxmlXmlDocument | undefined;
  let legacyAuthorImport: {partPath:string; authors:readonly OoxmlXmlElement[]} | undefined;
  let modernAuthorImport: { partPath: string; authors: OoxmlXmlElement[] } | undefined;
  const threadOwners = new Map<string,{original:string;id:string}>();

  function reserve(part: string) {
    const existing = imported.get(part);
    if (existing) return existing;
    if (part === from.parts.presentation || !source.has(part)) throw new Error('Invalid PPTX import dependency: ' + part);
    const extension = path.extname(part);
    const stem = path.join(path.dirname(part), path.basename(part, extension) + '-import');
    let count = offsets.get(stem) ?? 1;
    let copied: string;
    do { copied = stem + count++ + extension } while (usedPaths.has(partKey(copied)) || usedPaths.has(partKey(relationshipPart(copied))));
    offsets.set(stem, count);
    usedPaths.add(partKey(copied));
    usedPaths.add(partKey(relationshipPart(copied)));
    imported.set(part, copied);
    copyQueue.push(part);
    importParts.set(copied, {
      partPath: copied, sourcePart: part, ...optionalField('contentType', ooxmlContentTypeForPart(from.packageModel.contentTypes, part)),
      relationships: [],
    });
    return copied;
  }

  function addPresentationRelationship(kind: string, destination: string, type = documentRelationships + '/' + kind) {
    const id = allocateRelationshipId(mainRelationships);
    const relationship: OoxmlPackageRelationship = { id, type, target: relativeTarget(currentPart, destination), targetMode: 'Internal', resolvedTarget: destination };
    mainRelationships.push(relationship);
    upsert.push(relationship);
    return id;
  }

  if (designOnly) {
    if (!from.parts.slideMasters.length) throw new Error('The PPTX template has no slide master');
    for (const master of from.parts.slideMasters) copiedMasters.add(reserve(master.partPath));
  }
  const declarations = slides.map(slide => {
    const id = allocatePptxNativeId(slideIds, 256, PPTX_MAX_SLIDE_ID);
    slideIds.add(id);
    for (const link of slide.relationships) {
      if (link.type !== PPTX_MODERN_COMMENTS_RELATIONSHIP) continue;
      if (threadOwners.has(link.resolvedTarget)) throw new Error('PPTX modern comments cannot be shared by two slides');
      threadOwners.set(link.resolvedTarget, { original: slide.id, id });
    }
    const copied = reserve(slide.partPath);
    unselected.delete(slide.partPath);
    const relationshipId = addPresentationRelationship('slide', copied);
    return { id, relationshipId };
  });
  const insertedSlides = declarations.map(({ id }) => id);
  if (threadOwners.size) modernAuthorImport = importModernAuthors();

  for (let index = 0; index < copyQueue.length; index++) {
    const part = copyQueue[index];
    if (!part) throw new Error('Missing PPTX import source');
    const copied = imported.get(part);
    if (!copied) throw new Error('Missing PPTX import path');
    const omittedLinks = new Set<string>();
    const omittedSlides = new Set<string>();
    const relationships: OoxmlPackageRelationship[] = [];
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
      let destination: string;
      if (kind === 'slideLayout' && useDestination) {
        const link = { ...relationship };
        relationships.push(link);
        deferredLayouts.push({link, copied, target, suffix});
        continue;
      }
      else if (kind === 'notesMaster' && notesMaster) destination = notesMaster;
      else destination = reserve(target);
      if (kind === 'notesMaster' && !notesMaster) importedNotesMaster = destination;
      if (kind === 'slideMaster' && !useDestination) copiedMasters.add(destination);
      relationships.push({ ...relationship, target: relativeTarget(copied, destination) + suffix, resolvedTarget: destination + suffix });
    }
    const record = importParts.get(copied);
    if (!record) throw new Error('Missing PPTX import part');
    record.relationships = relationships;
    const type = record.contentType;
    const isSlide = type?.endsWith('.slide+xml');
    const isModernComments = type === PPTX_MODERN_COMMENTS_CONTENT_TYPE;
    const isLegacyComments = !isModernComments && type?.endsWith('.comments+xml');
    if (omittedLinks.size || isModernComments || isLegacyComments || (useDestination && isSlide)) {
      const copiedDocument = load(source, part);
      if (omittedLinks.size) removeImportedLinks(copiedDocument, omittedLinks, omittedSlides, relationshipAttributes);
      if (useDestination && isSlide) useDestinationColorMapping(copiedDocument, from.profile);
      if (isModernComments) {
        const owner = threadOwners.get(part);
        if (!owner) throw new Error('PPTX imported comment thread has no owning slide');
        rebindPptxModernCommentPart(copiedDocument, owner.original, owner.id);
      }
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

  function importModernAuthors() {
    const roster = pptxRelationshipsFor(from.packageModel, from.parts.presentation)
      .find(link => link.type === PPTX_MODERN_AUTHORS_RELATIONSHIP);
    if (!roster) throw new Error('PPTX imported modern comments require an author list');
    const sourcePart = roster.resolvedTarget;
    const existing = mainRelationships.find(link => link.type === PPTX_MODERN_AUTHORS_RELATIONSHIP)?.resolvedTarget;
    if (!existing) {
      addPresentationRelationship('authors', reserve(sourcePart), PPTX_MODERN_AUTHORS_RELATIONSHIP);
      return;
    }
    // One author roster per presentation. Refuse a GUID collision rather
    // than attributing the pasted conversation to a different person.
    imported.set(sourcePart, existing);
    const known = new Map(live.modernCommentAuthors.map((author) => [author.id.toUpperCase(), author]));
    const list = root(load(source, sourcePart));
    // A new reply's author may exist only in the live AST. Cutting the
    // original page also removes the pending change that would write it.
    const staged = new Set(priorImports.flatMap((item) => item.modernCommentAuthors?.authors ?? [])
      .map((author: OoxmlXmlElement) => attribute(author, 'id')?.toUpperCase()));
    const additions: OoxmlXmlElement[] = [];
    for (const author of elementChildrenInNamespace(list, 'author', PPTX_MODERN_COMMENTS_NAMESPACE)) {
      const id = attribute(author, 'id')?.toUpperCase();
      const prior = id && known.get(id);
      if (prior) {
        if ((['providerId','userId','name','initials'] as const).some(field => prior[field] !== attribute(author, field))) {
          throw new Error('Conflicting PPTX modern comment author: ' + id);
        }
        if (prior.meta?.dirtyState !== 'created' || staged.has(id)) continue;
      }
      additions.push(copyAuthor(list, author));
    }
    if (additions.length) return { partPath: existing, authors: additions };
    return undefined;
  }

  function copyAuthor(list: OoxmlXmlElement, author: OoxmlXmlElement) {
    const copy = cloneOoxmlNode(author);
    for (const declaration of list.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns)) {
      if (!copy.attributes.some(({ name }) => name.qualifiedName === declaration.name.qualifiedName)) copy.attributes.push(declaration);
    }
    return copy;
  }

  function importLegacyAuthors() {
    const sourcePart = from.parts.commentAuthors?.partPath;
    if (!sourcePart) return new Map<string | undefined,string>();
    const existingPart = live.commentAuthors[0]?.partPath ?? mainRelationships.find(
      rel => rel.type?.endsWith('/commentAuthors'))?.resolvedTarget;
    const authorsPart = existingPart ?? reserve(sourcePart);
    const authors = load(source, sourcePart);
    const ids = new Map<string | undefined,string>();
    if (!existingPart) {
      addPresentationRelationship('commentAuthors', authorsPart);
      return ids;
    }
    // Parse the comments against the same renumbered roster that will be
    // emitted. Otherwise live reads lose author names until the first save.
    imported.set(sourcePart, authorsPart);
    legacyRoster = authors;
    let next = Math.max(-1, ...live.commentAuthors.map((author) => Number(author.id)).filter(Number.isSafeInteger)) + 1;
    const additions: OoxmlXmlElement[] = [];
    for (const author of elementChildrenInNamespace(root(authors), 'cmAuthor', presentationml)) {
      const id = String(next++);
      const copy = copyAuthor(root(authors), author);
      setOoxmlAttribute(copy, ooxmlName('', 'id', ''), id);
      ids.set(attribute(author, 'id'), id);
      setOoxmlAttribute(author, ooxmlName('', 'id', ''), id);
      additions.push(freezePptxTiming(copy));
    }
    legacyAuthorImport = Object.freeze({ partPath: authorsPart, authors: Object.freeze(additions) });
    return ids;
  }

  const masters: { id: number; relationshipId: string }[] = [];
  for (const master of copiedMasters) {
    while (masterIds.has(nextMasterId)) nextMasterId++;
    if (nextMasterId > 4_294_967_295) throw new Error('PPTX has exhausted its available master IDs');
    const record = importParts.get(master);
    if (!record) throw new Error('Missing PPTX master');
    record.syntax ??= load(source, record.sourcePart);
    const layoutCount = renumberLayoutDeclarations(record.syntax, nextMasterId, masterIds, presentationml);
    masters.push({ id: nextMasterId, relationshipId: addPresentationRelationship('slideMaster', master) });
    nextMasterId += layoutCount + 1;
  }
  const notesMasterDeclaration = importedNotesMaster
    ? Object.freeze({ relationshipId: addPresentationRelationship('notesMaster', importedNotesMaster) }) : undefined;
  // Parse only the donor. Bind its selected slides and retained syntax directly
  // to allocated identities. No target entries are constructed or written here.
  const syntax = new Map([...importParts.values()].flatMap(part => part.syntax ? [[part.sourcePart, part.syntax] as const] : []));
  if (legacyRoster && from.parts.commentAuthors) syntax.set(from.parts.commentAuthors.partPath, legacyRoster);
  const donor = parsePptxPresentationAst(source, { ...from, parts: { ...from.parts,
    slides: slides.map((slide, index) => ({ ...slide, ...declarations[index] })),
  } }, new Set(insertedSlides), syntax);
  const layouts = useDestination ? pptxLayoutMatches(donor.presentation, live, position, command.preferExistingLayout === true) : undefined;
  function layoutFor(path: string) {
    const destination = layouts?.get(path)?.target?.partPath;
    if (!destination) throw new Error('PPTX destination layout is unavailable for ' + path);
    return destination;
  }
  for (const {link,copied,target,suffix} of deferredLayouts) {
    const destination = layoutFor(target);
    link.target = relativeTarget(copied,destination) + suffix;
    link.resolvedTarget = destination + suffix;
  }
  const importedPackage = importCustomXml(live.package,donor.presentation.package,live.conformance,imported,importParts,source);
  const edit = Object.freeze({
    kind: 'presentation.importSlides', position, presentationPart: currentPart, relationshipAttributes,
    slides: Object.freeze(declarations.map(item => Object.freeze(item))), masters: Object.freeze(masters.map(item => Object.freeze(item))),
    ...optionalField('notesMaster', notesMasterDeclaration),
    relationships: Object.freeze(upsert.map(item => Object.freeze(item))),
    ...optionalField('commentAuthors', legacyAuthorImport), ...optionalField('modernCommentAuthors', modernAuthorImport),
    parts: Object.freeze([...importParts.values()].map(({ partPath, sourcePart, contentType, syntax, relationships }) => {
      const bytes = !syntax && source.get(sourcePart);
      if (!syntax && !bytes) throw new Error('Missing PPTX import source part: ' + sourcePart);
      return Object.freeze({
      partPath, ...optionalField('contentType', contentType), relationships: Object.freeze(relationships.map(item => Object.freeze(item))),
      ...(syntax ? { syntax: freezeDocument(syntax) } : bytes ? { bytes: Buffer.from(bytes).toString('base64') } : {}),
      });
    })),
  });
  const owner = !designOnly && previousAst.presentation.sections.find((section) => anchorSlide && section.slideIds.includes(anchorSlide.id));

  const imports = bindImportedPresentation(donor, edit, imported);
  if (useDestination) {
    imports.presentation.slides = imports.presentation.slides.map((page, i) => {
      const previous = slides[i]?.layout?.partPath;
      if (!previous) return page;
      const layout = destinationLayouts.find((item) => item.partPath === layoutFor(previous));
      if (!layout) throw new Error('PPTX destination layout is unavailable');
      const master = live.masters.find((item) => item.partPath === layout.master?.partPath);
      const themeSource = omitUndefined({ ...page.themeSource, override: undefined, overridePart: undefined,
        // A missing clrMapOvr inherits the destination layout. The native
        // writer only replaces a present override with masterClrMapping.
        useMasterMapping: !!(page.themeSource?.useMasterMapping || page.themeSource?.mapping), mapping: undefined });
      const sourceSlide = itemAt(donor.presentation.slides, i);
      const projected = projectPptxSlideDesign({ ...donor, presentation: live },
        { ...sourceSlide, themeSource }, layout, master,
        donor.presentation.layouts.find((item) => item.partPath === previous),
        donor.presentation.masters.find((item) => item.partPath === sourceSlide.master?.partPath), source);
      return omitUndefined({ ...page, ...imports.rebind(projected.nextSlide), master: projected.nextSlide.master,
        layout: projected.nextSlide.layout, theme: projected.nextSlide.theme,
        inheritedElements: projected.nextSlide.inheritedElements });
    });
  }
  const slidesWithMeta = [...previousAst.presentation.slides];
  slidesWithMeta.splice(position, 0, ...imports.presentation.slides.map((slide: PresentationSlide) =>
    Object.freeze({ ...slide, meta: createNodeMeta({ ...slide.meta, dirtyState: 'created' }) })));
  const sections = owner ? importSectionMembership(previousAst.presentation.sections, owner, slidesWithMeta, insertedSlides)
    : previousAst.presentation.sections;
  const structuralChanges: {kind:string;nodeId:string;parentNodeId:string;position?:number}[] = insertedSlides.map((id, index) => Object.freeze({
    kind: 'insert', nodeId: 'pptx:slide:' + id, parentNodeId: 'pptx:presentation:slides', position: position + index,
  }));
  if (designOnly) {
    for (const master of imports.presentation.masters) structuralChanges.push(Object.freeze({
      kind: 'insert', nodeId: 'pptx:design:' + master.partPath, parentNodeId: 'pptx:presentation:masters',
    }));
    if (!structuralChanges.length) throw new Error('No PPTX master could be bound to the presentation');
  }
  const changedNodeIds = Object.freeze([designOnly ? 'pptx:presentation:masters' : 'pptx:presentation:slides',
    ...structuralChanges.map(change => change.nodeId)]);
  const meta = createNodeMeta({ ...previousAst.meta, dirtyState: 'modified' });
  return {
    ast: Object.freeze({
      ...previousAst, meta,
      dirtyNodeIds: Object.freeze([...new Set([...previousAst.dirtyNodeIds, ...changedNodeIds, ...(owner ? ['pptx:presentation:sections'] : [])])]),
      slideOrderDirty: !designOnly || previousAst.slideOrderDirty,
      structuralEdits: Object.freeze([...previousAst.structuralEdits, edit]),
      ...importResources(previousAst, imports, edit.parts),
      presentation: Object.freeze({
        ...appendPresentationParts(previousAst.presentation, imports.presentation),
        package: importedPackage,
        meta, sections, slides: Object.freeze(slidesWithMeta), slideCount: slidesWithMeta.length,
      }),
    }),
    result: Object.freeze({
      changed: true, changedNodeIds,
      structuralChanges: Object.freeze(structuralChanges),
      inverse: designOnly ? Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind })
        : Object.freeze({ kind: 'document.batch', commands: Object.freeze(insertedSlides.map(slideId => ({ kind: 'presentation.deleteSlide', slideId }))) }),
    }),
  };
}

function freezeDocument(document: OoxmlXmlDocument) {
  if (document.declaration) Object.freeze(document.declaration);
  const children = document.children.map(freezePptxTiming);
  Object.freeze(children);
  return Object.freeze({ ...document, children });
}

function importSectionMembership(sections: readonly Section[], owner: Section, slides: readonly PresentationSlide[], inserted: readonly string[]) {
  const membership = new Set([...owner.slideIds, ...inserted]);
  return Object.freeze(sections.map(section => section === owner
    ? Object.freeze({ ...section, slideIds: Object.freeze(slides.map(slide => slide.id).filter(id => membership.has(id))) }) : section));
}

function appendUnique<T>(existing: readonly T[], imported: readonly T[], key: keyof T) {
  const known = new Set(existing.map(item => item[key]));
  const additions = imported.filter(item => !known.has(item[key]));
  return additions.length ? Object.freeze([...existing, ...additions]) : existing;
}

function appendPresentationParts(current: Deck, imported: Bound['presentation']) {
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

function importResources(current: PresentationSnapshot, imported: Bound, parts: readonly ImportPart[]) {
  const previewPaths = new Set(imported.resourcePaths);
  const assets = parts.flatMap(part => part.bytes !== undefined && previewPaths.has(part.partPath) ? [[part.partPath, Object.freeze({dataBase64:part.bytes})] as const] : []);
  return {
    resourcePaths: Object.freeze([...new Set([...current.resourcePaths, ...imported.resourcePaths])].sort()),
    resourceMimeTypes: Object.freeze({ ...imported.resourceMimeTypes, ...current.resourceMimeTypes }),
    importedRelationships: Object.freeze({ ...current.importedRelationships,
      ...Object.fromEntries(parts.map(part => [part.partPath, part.relationships] as const)) }),
    importedSlideAssets: Object.freeze({ ...current.importedSlideAssets,
      ...Object.fromEntries(assets) }),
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

function load(entries: OoxmlArchiveEntries, part: string) {
  return parseOoxmlXml(readArchiveText(entries, part), part);
}

function partKey(part: string) {
  return decodeURIComponent(part).normalize('NFC').toLocaleLowerCase('en-US');
}

function selectSlides<T>(slides: readonly T[], numbers?: readonly number[]) {
  if (!slides.length) throw new Error('PPTX source has no slides');
  if (numbers === undefined) return slides;
  if (!isList(numbers) || !numbers.length || numbers.some(page => !Number.isSafeInteger(page) || page < 1 || page > slides.length)
      || new Set(numbers).size !== numbers.length) {
    throw new RangeError('PPTX import slide numbers must be unique and within the source presentation');
  }
  return numbers.map(page => itemAt(slides, page - 1));
}

function useDestinationColorMapping(document: OoxmlXmlDocument, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const mapping = firstChildInNamespace(root(document), 'clrMapOvr', profile.presentationml);
  const direct = firstChildInNamespace(mapping, 'overrideClrMapping', profile.drawingml);
  if (mapping && direct) {
    const index = mapping.children.indexOf(direct);
    mapping.children.splice(index, 1, ooxmlElement(ooxmlName(direct.name.prefix, 'masterClrMapping', profile.drawingml),
      direct.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns)));
  }
}

function renumberLayoutDeclarations(document: OoxmlXmlDocument, start: number, usedIds: Set<unknown>, namespace: string) {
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
