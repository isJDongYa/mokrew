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
import { optionalField, omitUndefined, itemAt, isList } from '@mokrew/contracts/field-values';
import { pptxDictionary } from './dictionary.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { copyCustomXmlOwner, removeCustomXmlOwner } from './customXml.js';
import { pptxSlideLabel } from './slideLabel.js';
import { newPptxDrawingId } from './nodeIdentity.js';
import { randomInt } from 'node:crypto';
import { posix as path } from 'node:path';
import { pptxSlideRemoval } from './slideRemoval.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  inheritedPptxSlideElements,
  pptxPartReference,
} from '../presentation/presentationModel.js';
import { copiedPptxCommentId } from '../presentation/modernCommentCopies.js';
import { allocatePptxNativeId, PPTX_MAX_SLIDE_ID } from './nodeIdentity.js';
import { copyPptxMediaSources } from './mediaResources.js';
import { copyPptxModernCommentAnchor, copyPptxModernCommentChanges } from './modernCommentChanges.js';
import { allocatePptxChartParts } from './chartInsertion.js';
import { allocatePptxDiagramParts, rebasePptxCreatedDiagramMarkup } from './diagramCreation.js';

const DEFAULT_BACKGROUND = Object.freeze({
  kind: 'properties',
  fill: Object.freeze({ kind: 'solid', color: '#FFFFFF' }),
});

const slideOrderNode = 'pptx:presentation:slides';
type Sections = PresentationSnapshot['presentation']['sections'];
const sectionRosterNode = 'pptx:presentation:sections';
type SlideCollection = Pick<PresentationSnapshot['presentation'], 'slides' | 'sections'>;
type RebaseableDrawing = PresentationDrawing & { readonly detachedData?: boolean };
type ModernCommentReply = PresentationSlide['modernComments'][number]['replies'][number];

function destinationSection(sections: Sections, sectionId: string | undefined, neighboringSlideId: string | undefined) {
  if (sectionId === undefined) return sections.find(section => section.slideIds.includes(neighboringSlideId ?? ''));
  if (sectionId === null) return undefined;
  const target = sections.find(section => section.id === sectionId);
  if (!target) throw new Error(`PPTX section was not found: ${sectionId}`);
  return target;
}

// Check only the placement of the inserted block. Imported decks may already
// contain gaps which an unrelated edit must not repair or reject.
function assertSectionPlacement(sections: Sections, slides: readonly PresentationSlide[], position: number, count: number, target: Sections[number] | undefined) {
  if (!sections.length) return;
  const left = slides[position - 1]?.id, right = slides[position + count]?.id;
  if (!target) {
    if (sections.some(section => section.slideIds.includes(left ?? '') && section.slideIds.includes(right ?? ''))) {
      throw new RangeError('PPTX unassigned slides cannot split a section');
    }
    return;
  }
  if (target.slideIds.includes(left ?? '') || target.slideIds.includes(right ?? '')) return;

  // An empty section, including one whose entire contents are moving, fits
  // between the preceding and following sections.
  const positions = new Map(slides.map((slide, index: number) => [slide.id, index]));
  const destination = sections.indexOf(target);
  for (const [index, section] of sections.entries()) {
    for (const id of section.slideIds) {
      const at = positions.get(id);
      if (at === undefined || (at >= position && at < position + count)) continue;
      if (at < position ? index >= destination : index <= destination) {
        throw new RangeError('PPTX slide position is outside the target section');
      }
    }
  }
}

function assignSlidesToSection(sections: Sections, orderedSlides: readonly PresentationSlide[], movedIds: Set<string>, destination: Sections[number] | undefined, position: number) {
  let changed = false;
  const updated = sections.map(section => {
    const slideIds = section.slideIds.filter((id: string) => !movedIds.has(id));
    if (section === destination) {
      const index = slideIds.indexOf(orderedSlides[position - 1]?.id ?? '');
      const next = slideIds.indexOf(orderedSlides[position + movedIds.size]?.id ?? '');
      const offset = index >= 0 ? index + 1 : next >= 0 ? next : slideIds.length;
      slideIds.splice(offset, 0, ...orderedSlides.slice(position, position + movedIds.size).map((slide) => slide.id));
    }
    if (slideIds.length === section.slideIds.length && slideIds.every((id: string, index: number) => id === section.slideIds[index])) return section;
    changed = true;
    return Object.freeze({ ...section, slideIds: Object.freeze(slideIds) });
  });
  return changed ? Object.freeze(updated) : sections;
}

export function movePptxAstSlides(ast: PresentationSnapshot, command: PresentationEdit) {
  const { slides, sections } = ast.presentation;
  const single = command.kind === 'presentation.moveSlide';
  const requested = single ? (command.slideId ? [command.slideId] : []) : command.slideIds;
  if (!isList(requested) || !requested.length || requested.some(id => typeof id !== 'string' || !id)) {
    throw new TypeError('PPTX slide moves require at least one slide ID');
  }
  const ids: readonly string[] = requested;
  const moving = new Set(ids);
  if (moving.size !== ids.length) throw new TypeError('PPTX slide moves require distinct slide IDs');
  const positions = new Map(slides.map((slide, index: number) => [slide.id, index]));
  for (const id of moving) if (!positions.has(id)) throw new Error(`PPTX slide was not found: ${id}`);
  const limit = slides.length - Number(single);
  if (typeof command.position !== 'number' || !Number.isSafeInteger(command.position) || command.position < 0 || command.position > limit) {
    throw new TypeError(`PPTX slide position must be between 0 and ${limit}`);
  }
  const previousPosition = positions.get(ids[0] ?? '');
  if (single && previousPosition === command.position && command.sectionId === undefined) return { ast, changed: false };
  // Single-slide callers use a final index. Dragging a selection supplies the gap in the original order.
  const insertion = single ? command.position
    : slides.slice(0, command.position).filter((slide) => !moving.has(slide.id)).length;
  const ordered = slides.filter((slide) => !moving.has(slide.id));
  ordered.splice(insertion, 0, ...slides.filter((slide) => moving.has(slide.id)));
  const destination = destinationSection(sections, command.sectionId, (slides[command.position] ?? slides.at(-1))?.id);
  const orderChanged = ordered.some((slide, index: number) => slide !== slides[index]);
  if (!orderChanged && ids.every(id => destinationSection(sections, undefined, id) === destination)) return { ast, changed: false };
  assertSectionPlacement(sections, ordered, insertion, moving.size, destination);
  const relocated = assignSlidesToSection(sections, ordered, moving, destination, insertion);
  const changedNodes = [slideOrderNode, ...(relocated === sections ? [] : [sectionRosterNode])];
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(ordered), sections: relocated }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodes])]),
      dirtyFields: orderChanged ? addDirtyField(ast.dirtyFields, slideOrderNode, 'order') : ast.dirtyFields,
      slideOrderDirty: orderChanged || ast.slideOrderDirty,
    }),
    changed: true,
    changedNodeIds: Object.freeze(changedNodes),
    structuralChanges: Object.freeze(ordered.flatMap((slide, index: number) => moving.has(slide.id) ? [Object.freeze({
      kind: 'move', nodeId: `pptx:slide:${slide.id}`,
      ...optionalField('before', positions.get(slide.id)), after: index,
      ...optionalField('beforeSectionId', sections.find((section) => section.slideIds.includes(slide.id))?.id),
      ...optionalField('afterSectionId', destination?.id),
    })] : [])),
    inverse: Object.freeze(single && command.sectionId === undefined
      ? { kind: command.kind, ...optionalField('slideId', ids[0]), ...optionalField('position', previousPosition) }
      : { kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

// Choose the same vacant sibling as the lifecycle writer, including parts
// which exist in the OPC source without being in the slide list. A deletion
// in this transaction frees its slot for subsequent additions.
function nextSlidePart(ast: PresentationSnapshot, source: string | undefined = undefined) {
  const directory = source ? path.dirname(source) : path.join(path.dirname(ast.presentation.partPath), 'slides');
  const extension = source ? path.extname(source) || '.xml' : '.xml';
  const occupied = new Set(ast.source.parts.map((part) => part.partPath));
  for (const edit of ast.structuralEdits) {
    if (edit.kind === 'presentation.deleteSlide' && edit.removedPart) occupied.delete(edit.removedPart);
    if (edit.kind === 'presentation.importSlides') for (const part of edit.parts ?? []) {
      occupied.add(typeof part === 'string' ? part : part.partPath);
    }
  }
  for (const slide of ast.presentation.slides) occupied.add(slide.partPath);
  for (let index = 1; ; index++) {
    const part = path.join(directory, 'slide' + index + extension);
    if (!occupied.has(part)) return part;
  }
}

function insertSlide(presentation: SlideCollection, slide: PresentationSlide, position: number, sectionId: string | undefined) {
  const slides = [...presentation.slides];
  const neighbor = slides[position - 1] ?? slides[position];
  const destination = destinationSection(presentation.sections, sectionId, neighbor?.id);
  slides.splice(position, 0, slide);
  assertSectionPlacement(presentation.sections, slides, position, 1, destination);
  const sections = destination
    ? assignSlidesToSection(presentation.sections, slides, new Set([slide.id]), destination, position)
    : presentation.sections;
  return { slides: Object.freeze(slides), sections, sectionNodes: sections === presentation.sections ? [] : [sectionRosterNode] };
}

export function addPptxAstSlide(ast: PresentationSnapshot, command: PresentationEdit) {
  const slides = ast.presentation.slides;
  const position = command.position ?? slides.length;
  if (typeof position !== 'number' || !Number.isSafeInteger(position) || position < 0 || position > slides.length) {
    throw new TypeError(`PPTX slide insertion position must be between 0 and ${slides.length}: ${position}`);
  }
  if (command.name !== undefined && (typeof command.name !== 'string' || command.name.length === 0)) {
    throw new TypeError('name must be non-empty text');
  }
  const active = slides[position - 1] ?? slides[position];
  const layouts = ast.presentation.layouts;
  const sameMaster = (layout: PresentationSnapshot['presentation']['layouts'][number]) => active?.master && layout.master?.partPath === active.master.partPath;
  const layout = command.layoutPartPath
    ? layouts.find(({ partPath }) => partPath === command.layoutPartPath)
    : layouts.find((item) => item.type === 'blank' && sameMaster(item))
      ?? layouts.find((item) => item.type === 'blank') ?? layouts.find(sameMaster) ?? layouts[0];
  if (!layout) throw new Error('PPTX cannot add a slide without an available slide layout');
  const master = layout.master
    ? ast.presentation.masters.find(({ partPath }) => partPath === layout.master?.partPath)
    : undefined;
  const slideId = allocateSlideId(ast);
  const name = command.name ?? `Slide ${slides.length + 1}`;
  const inheritedBackground = layout.background ?? master?.background ?? DEFAULT_BACKGROUND;
  const emptyElements = Object.freeze([]);
  const slide = Object.freeze({
    id: slideId,
    partPath: nextSlidePart(ast),
    name,
    hidden: false,
    showMasterShapes: true,
    showMasterPlaceholderAnimations: true,
    background: inheritedBackground,
    inheritedBackground,
    inheritedBackgroundOrigin: layout.background ? 'layout' : master?.background ? 'master' : 'default',
    backgroundOrigin: layout.background ? 'layout' : master?.background ? 'master' : 'default',
    directElements: emptyElements,
    elements: emptyElements,
    inheritedElements: inheritedPptxSlideElements(layout, master, true),
    layout: pptxPartReference(layout),
    ...(master ? { master: pptxPartReference(master) } : {}),
    ...(master?.theme ? { theme: master.theme } : {}),
    notes: Object.freeze({
      text: '',
      elements: emptyElements,
      inheritedElements: emptyElements,
    }),
    comments: emptyElements,
    modernComments: emptyElements,
    animations: emptyElements,
    customerData: emptyElements,
    tags: emptyElements,
    meta: createNodeMeta({
      nodeId: `pptx:slide:${slideId}`,
      dirtyState: 'created',
      extensionSlots: [],
    }),
  });
  const { slides: nextSlides, sections, sectionNodes } = insertSlide(ast.presentation, slide, position, command.sectionId);
  const nodeId = `pptx:slide:${slideId}`;
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        slides: nextSlides,
        slideCount: nextSlides.length,
        sections,
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId, 'pptx:presentation:slides', ...sectionNodes])]),
      dirtyFields: addDirtyField(ast.dirtyFields, 'pptx:presentation:slides', 'children'),
      structuralEdits: Object.freeze([
        ...ast.structuralEdits,
        Object.freeze({
          kind: 'presentation.addSlide',
          allocatedSlideId: slideId,
          position,
          name,
          layoutPartPath: layout.partPath,
        }),
      ]),
    }),
    changed: true,
    changedNodeIds: Object.freeze(['pptx:presentation:slides', nodeId, ...sectionNodes]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'insert',
      nodeId,
      parentNodeId: 'pptx:presentation:slides',
      position,
    })]),
    inverse: Object.freeze({ kind: 'presentation.deleteSlide', slideId }),
  });
}

export function duplicatePptxAstSlide(ast: PresentationSnapshot, command: PresentationEdit,
  copyTextBodies: (ast: PresentationSnapshot, slide: PresentationSlide) => PresentationSnapshot['textBodiesBySlide'][string] | undefined) {
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) {
    throw new TypeError('slideId must be non-empty text');
  }
  const source = ast.presentation.slides.find(({ id }: { id: string }) => id === command.slideId);
  if (!source) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const position = command.position ?? ast.presentation.slides.length;
  if (typeof position !== 'number' || !Number.isSafeInteger(position) || position < 0 || position > ast.presentation.slides.length) {
    throw new TypeError(`PPTX slide insertion position must be between 0 and ${ast.presentation.slides.length}: ${position}`);
  }
  if (command.name !== undefined && (typeof command.name !== 'string' || command.name.length === 0)) {
    throw new TypeError('name must be non-empty text');
  }
  const sourceNodeId = `pptx:slide:${source.id}`;

  const slideId = allocateSlideId(ast);
  const name = command.name ?? `${pptxSlideLabel(source, ast.presentation.slides.indexOf(source))} (Copy)`;
  // Assign the random number once per AST operation, before capturing the
  // slide and comment snapshots. Undo/redo and both writers reuse this ID.
  let creationId: number | undefined;
  if (source.creationId !== undefined) {
    const used = new Set(ast.presentation.slides.map((slide) => slide.creationId));
    do { creationId = randomInt(0x1_0000_0000); } while (used.has(creationId));
  }
  const partPath = nextSlidePart(ast, source.partPath);
  const chartParts = new Map(ast.shapeStructureEdits.flatMap(edit => edit.kind === 'insertChart' && edit.slideId === source.id
    ? [[edit.shapeId, allocatePptxChartParts(ast.source, slideId, edit.shapeId)] as const] : []));
  const diagramParts = new Map(ast.shapeStructureEdits.flatMap(edit => edit.kind === 'insertDiagram' && edit.slideId === source.id
    ? [[edit.shapeId, allocatePptxDiagramParts(ast.source, slideId, edit.shapeId)] as const] : []));
  const drawingCreationIds = pptxDictionary<string>();
  const rebaseDrawings = (drawings: readonly RebaseableDrawing[]): readonly RebaseableDrawing[] => drawings.map(drawing => {
    if (drawing.drawingCreationId) {
      const drawingCreationId = drawingCreationIds[drawing.id] ??= newPptxDrawingId();
      drawing = { ...drawing, drawingCreationId };
    }
    // The lifecycle writer clones every chart and its workbook into a private
    // part graph. Do not include this pending copy in the original's owners.
    if (drawing.type === 'chart' && drawing.sourceWorkbook?.kind === 'embedded') {
      drawing = { ...drawing, detachedData: true };
    }
    const parts = chartParts.get(drawing.id);
    const diagram = diagramParts.get(drawing.id);
    const children = drawing.children ? rebaseDrawings(drawing.children) : undefined;
    return parts ? { ...drawing, partPath: parts.chartPart,
      sourceWorkbook: { kind: 'embedded' as const, relationshipId: drawing.sourceWorkbook?.relationshipId, partPath: parts.workbookPart } }
      : diagram && drawing.diagram && drawing.diagramMarkup ? { ...drawing, diagram: { ...drawing.diagram, parts: diagram },
        diagramMarkup: rebasePptxCreatedDiagramMarkup(drawing.diagramMarkup,diagram) }
      : children ? { ...drawing, children } : drawing;
  });
  const { inferredName: _inferredName, relationshipId: _sourceRelationship, ...sourceFields } = source;
  const copy = Object.freeze({
    // The source is immutable. In particular, the theme retains the
    // master's font-scheme identity (including any layout overrides).
    ...sourceFields,
    ...(creationId !== undefined ? { creationId } : {}),
    id: slideId,
    partPath,
    name,
    directElements: deepFreeze(structuredClone(rebaseDrawings(source.directElements ?? []))),
    elements: decorateElements(deepFreeze(structuredClone(rebaseDrawings(source.elements))), slideId),
    comments: Object.freeze(source.comments.map((comment) => Object.freeze(omitUndefined({
      ...deepFreeze(structuredClone(comment)),
      partPath: undefined,
      meta: createNodeMeta({
        nodeId: `pptx:comment:${slideId}:${comment.authorId}:${comment.id}`,
        dirtyState: 'created',
        extensionSlots: [],
      }),
    })))),
    modernComments: Object.freeze(source.modernComments.map(comment => {
      const copy = deepFreeze(structuredClone(comment));
      const commentId = copiedPptxCommentId(copy.id, slideId);
      return Object.freeze(omitUndefined({
        ...copy,
        id: commentId,
        anchor: copyPptxModernCommentAnchor(copy.anchor, source.id, slideId, creationId),
        partPath: undefined,
        meta: createNodeMeta({ nodeId: `pptx:modern-comment:${slideId}:${commentId}`, dirtyState: 'created', extensionSlots: [] }),
        replies: Object.freeze(copy.replies.map((reply: ModernCommentReply) => {
          const replyId = copiedPptxCommentId(reply.id, slideId);
          return Object.freeze({ ...reply, id: replyId,
            meta: createNodeMeta({ nodeId: `pptx:modern-reply:${slideId}:${replyId}`, dirtyState: 'created', extensionSlots: [] }) });
        })),
      }));
    })),
    notes: Object.freeze(omitUndefined({
      ...deepFreeze(structuredClone(source.notes)),
      partPath: undefined,
    })),
    meta: createNodeMeta({
      nodeId: `pptx:slide:${slideId}`,
      dirtyState: 'created',
      extensionSlots: [],
    }),
  });
  const { slides, sections, sectionNodes } = insertSlide(ast.presentation, copy, position, command.sectionId);
  const nodeId = `pptx:slide:${slideId}`;
  const rootMeta = dirtyNodeMeta(ast.meta);
  const snapshot = captureCopiedSlideChanges(ast, source, copy, chartParts, diagramParts);
  const mediaSources = copyPptxMediaSources(ast, source);
  const textBodies = copyTextBodies(ast, source);
  const textPictures = snapshot?.textPictureAssets;
  const textLinks = ast.textLinks?.[source.id];
  const retired = ast.retiredIdentities.shapes[source.id];
  const authoredShapeIds = ast.authoredShapeIdsBySlide?.[source.id];
  const authoredGroupShapeIds = ast.authoredGroupShapeIdsBySlide?.[source.id];
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      ...(textLinks ? { textLinks: { ...ast.textLinks, [slideId]: textLinks } } : {}),
      ...(textPictures && Object.keys(textPictures).length ? {
        textPictureAssets: Object.freeze({ ...ast.textPictureAssets, ...textPictures }),
      } : {}),
      ...(textBodies ? {
        textBodiesBySlide: Object.freeze({ ...ast.textBodiesBySlide, [slideId]: textBodies }),
      } : {}),
      ...(authoredShapeIds ? {
        authoredShapeIdsBySlide: Object.freeze({ ...ast.authoredShapeIdsBySlide, [slideId]: authoredShapeIds }),
      } : {}),
      ...(authoredGroupShapeIds ? {
        authoredGroupShapeIdsBySlide: Object.freeze({ ...ast.authoredGroupShapeIdsBySlide, [slideId]: authoredGroupShapeIds }),
      } : {}),
      ...(retired?.length ? {
        retiredIdentities: Object.freeze({
          ...ast.retiredIdentities,
          shapes: Object.freeze({ ...ast.retiredIdentities.shapes, [slideId]: retired }),
        }),
      } : {}),
      ...(mediaSources ? {
        mediaSourcesBySlide: Object.freeze({ ...ast.mediaSourcesBySlide, [slideId]: mediaSources }),
      } : {}),
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        package: copyCustomXmlOwner(ast.presentation.package,source.partPath,partPath,source.notes?.partPath),
        slides,
        slideCount: slides.length,
        sections,
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId, 'pptx:presentation:slides', ...sectionNodes])]),
      dirtyFields: addDirtyField(ast.dirtyFields, 'pptx:presentation:slides', 'children'),
      structuralEdits: Object.freeze([
        ...ast.structuralEdits,
        Object.freeze({
          kind: 'presentation.duplicateSlide',
          ...(creationId !== undefined ? { creationId } : {}),
          ...(Object.keys(drawingCreationIds).length ? { drawingCreationIds: Object.freeze(drawingCreationIds) } : {}),
          allocatedSlideId: slideId,
          slideId: source.id,
          position,
          name,
          ...(snapshot ? { snapshot } : {}),
        }),
      ]),
    }),
    changed: true,
    changedNodeIds: Object.freeze(['pptx:presentation:slides', nodeId, ...sectionNodes]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'insert',
      nodeId,
      parentNodeId: 'pptx:presentation:slides',
      position,
      copiedFromNodeId: sourceNodeId,
    })]),
    inverse: Object.freeze({ kind: 'presentation.deleteSlide', slideId }),
  });
}

// Capture only the source's changes relative to its structural base. The compiler
// applies these to the new slide before compiling any subsequent edits.
function captureCopiedSlideChanges(ast: PresentationSnapshot, source: PresentationSlide, copy: PresentationSlide,
  chartParts: Map<string, ReturnType<typeof allocatePptxChartParts>>, diagramParts: Map<string, ReturnType<typeof allocatePptxDiagramParts>>) {
  const shapePrefix = `pptx:shape:${source.id}:`;
  const slideNodeId = `pptx:slide:${source.id}`;
  const dirtyFields = Object.freeze(Object.fromEntries(Object.entries(ast.dirtyFields).flatMap(([nodeId, fields]) => {
    if (nodeId === slideNodeId) return [[`pptx:slide:${copy.id}`, fields]];
    if (nodeId.startsWith(shapePrefix)) return [[`pptx:shape:${copy.id}:${nodeId.slice(shapePrefix.length)}`, fields]];
    return [];
  })));
  const editsOnCopy = <T extends {slideId?: string}>(edits: readonly T[] | undefined) => Object.freeze((edits ?? []).filter(edit => edit.slideId === source.id)
    .map(edit => Object.freeze({ ...edit, slideId: copy.id })));
  const shapeStructureEdits = Object.freeze(editsOnCopy(ast.shapeStructureEdits).map(edit => edit.kind === 'insertChart'
    ? Object.freeze({ ...edit, ...(chartParts.get(edit.shapeId) ?? allocatePptxChartParts(ast.source, copy.id, edit.shapeId)) })
    : edit.kind === 'insertDiagram' ? Object.freeze({ ...edit,
      markup: rebasePptxCreatedDiagramMarkup(edit.markup,diagramParts.get(edit.shapeId) ?? allocatePptxDiagramParts(ast.source, copy.id, edit.shapeId)) })
    : edit));
  const tableEdits = editsOnCopy(ast.tableEdits);
  const commentEdits = editsOnCopy(ast.commentEdits);
  const modernCommentEdits = copyPptxModernCommentChanges(ast.modernCommentEdits, source.id, copy.id, copy.creationId);
  const chartDataEdits = editsOnCopy(ast.chartDataEdits);
  const drawingEffectEdits = editsOnCopy(ast.drawingEffectEdits);
  const mediaChanges = ast.mediaResourceChanges?.[source.id];
  const dirtyNodeIds = Object.freeze(Object.keys(dirtyFields));
  const textPictureAssets = Object.freeze(Object.fromEntries(Object.entries(ast.textPictureAssets ?? {})
    .filter(([, asset]) => asset.slideIds.includes(source.id))
    .map(([part, asset]) => [part, Object.freeze({
      ...asset, slideIds: Object.freeze([...(asset).slideIds, copy.id]),
    })])));
  if (!dirtyNodeIds.length && !shapeStructureEdits.length && !tableEdits.length && !commentEdits.length
    && !modernCommentEdits.length && !chartDataEdits.length && !drawingEffectEdits.length && !mediaChanges
    && !Object.keys(textPictureAssets).length) return undefined;
  const mediaPaths = new Set(Object.values(mediaChanges ?? {}).flatMap(change =>
    [change.source, change.poster, ...(change.captions ?? [])].flatMap(link => link?.resourceId ? [link.resourceId] : [])));
  const picturePaths = new Set<string>();
  const addPictures = (shapes: readonly PresentationDrawing[]) => {
    for (const shape of shapes) {
      if (shape.fill?.kind === 'image' && shape.fill.partPath) picturePaths.add(shape.fill.partPath);
      if (shape.children) addPictures(shape.children);
    }
  };
  addPictures(copy.elements);
  if (copy.directBackground?.fill?.kind === 'image' && copy.directBackground.fill.partPath) picturePaths.add(copy.directBackground.fill.partPath);
  const pick = <T>(assets: Readonly<Record<string, T>> | undefined, paths: Set<string>): Readonly<Record<string, T>> => {
    const record: Readonly<Record<string, T>> = assets ?? {};
    const selected: [string, T][] = [];
    for (const [path, asset] of Object.entries(record)) {
      if (paths.has(path)) selected.push([path, asset]);
    }
    return Object.freeze(Object.fromEntries(selected));
  };
  const bodies = ast.textBodiesBySlide[source.id];
  const links = ast.textLinks?.[source.id];
  return Object.freeze({
    presentation: Object.freeze({ slides: Object.freeze([copy]) }),
    dirtyFields, dirtyNodeIds,
    shapeStructureEdits, tableEdits, commentEdits, modernCommentEdits, chartDataEdits, drawingEffectEdits,
    textBodiesBySlide: Object.freeze(bodies ? { [copy.id]: bodies } : {}),
    textLinks: links ? { [copy.id]: links } : {},
    textPictureAssets,
    pictureFillAssets: pick(ast.pictureFillAssets, picturePaths),
    mediaResourceChanges: Object.freeze(mediaChanges ? { [copy.id]: mediaChanges } : {}),
    mediaAssets: pick(ast.mediaAssets, mediaPaths),
    transitionSoundAssets: pick(ast.transitionSoundAssets,
      new Set(copy.transitionMarkup?.relationships.map(({ resolvedTarget }: { resolvedTarget: string }) => resolvedTarget))),
  });
}

export function deletePptxAstSlide(ast: PresentationSnapshot, command: PresentationEdit) {
  if (ast.presentation.slides.length <= 1) throw new Error('PPTX presentation must retain at least one slide');
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) {
    throw new TypeError('slideId must be non-empty text');
  }
  const position = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (position < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, position);
  const removal = pptxSlideRemoval(ast.presentation, slide);
  if (!removal.allowed) {
    const first = itemAt(removal.blocked, 0);
    throw new Error(`Cannot delete PPTX slide ${slide.id}: ${first.reason} (${first.source} ${first.id}${first.shapeId ? '/' + first.shapeId : ''}, ${removal.blocked.length} blocked)`);
  }
  const {pkg,retired} = removeCustomXmlOwner(ast.presentation.package,slide.partPath,slide.notes?.partPath);
  const showNode = 'pptx:presentation:show-properties';
  const dependentNodes = removal.range ? [showNode] : [];
  const slides = ast.presentation.slides.filter(({ id }: { id: string }) => id !== slide.id);
  const sections = Object.freeze(ast.presentation.sections.map((section) => Object.freeze({
    ...section,
    slideIds: Object.freeze(section.slideIds.filter((slideId: string) => slideId !== slide.id)),
  })));
  const customShows = Object.freeze(ast.presentation.customShows.map((show) => Object.freeze({
    ...show,
    slideIds: Object.freeze(show.slideIds.filter((slideId: string) => slideId !== slide.id)),
    relationshipIds: Object.freeze(show.relationshipIds.filter((relationshipId) =>
      relationshipId !== slide.relationshipId)),
  })));
  const slideNodeId = `pptx:slide:${slide.id}`;
  const shapeNodePrefix = `pptx:shape:${slide.id}:`;
  const dirtyFields = Object.freeze(Object.fromEntries(Object.entries(ast.dirtyFields)
    .filter(([nodeId]) => nodeId !== slideNodeId && !nodeId.startsWith(shapeNodePrefix))));
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      textBodiesBySlide: Object.freeze(Object.fromEntries(
        Object.entries(ast.textBodiesBySlide ?? {}).filter(([id]) => id !== slide.id),
      )),
      mediaSourcesBySlide: Object.freeze(Object.fromEntries(
        Object.entries(ast.mediaSourcesBySlide ?? {}).filter(([id]) => id !== slide.id),
      )),
      authoredShapeIdsBySlide: Object.freeze(Object.fromEntries(
        Object.entries(ast.authoredShapeIdsBySlide ?? {}).filter(([id]) => id !== slide.id),
      )),
      authoredGroupShapeIdsBySlide: Object.freeze(Object.fromEntries(
        Object.entries(ast.authoredGroupShapeIdsBySlide ?? {}).filter(([id]) => id !== slide.id),
      )),
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        slides: Object.freeze(slides),
        slideCount: slides.length,
        sections,
        customShows,
        package: pkg,
        ...(removal.range ? { showProperties: Object.freeze({
          ...ast.presentation.showProperties, selection: removal.range,
        }) } : {}),
      }),
      dirtyNodeIds: Object.freeze([...new Set([
        ...dependentNodes,
        ...ast.dirtyNodeIds.filter((nodeId: string) => nodeId !== slideNodeId && !nodeId.startsWith(shapeNodePrefix)),
        'pptx:presentation:slides',
      ])]),
      ...(retired.length && ast.customXmlEdits ? { customXmlEdits: ast.customXmlEdits.filter((edit) =>
        !retired.some(item => item.partPath === edit.partPath || item.propertiesPart === edit.partPath)) } : {}),
      dirtyFields: addDirtyField(removal.range ? addDirtyField(dirtyFields, showNode, 'selection') : dirtyFields,
        'pptx:presentation:slides', 'children'),
      structuralEdits: Object.freeze([
        ...ast.structuralEdits,
        Object.freeze({ kind: 'presentation.deleteSlide', slideId: slide.id, removedPart: slide.partPath, ...(retired.length ? {retiredCustomXml:retired} : {}) }),
      ]),
      shapeStructureEdits: filterSlideEdits(ast.shapeStructureEdits, slide.id),
      drawingEffectEdits: filterSlideEdits(ast.drawingEffectEdits ?? [], slide.id),
      tableEdits: filterSlideEdits(ast.tableEdits, slide.id),
      commentEdits: Object.freeze(ast.commentEdits.flatMap((edit) => {
        if (edit.slideId !== slide.id) return [edit];
        return edit.kind === 'presentation.addComment'
          ? [Object.freeze(omitUndefined({ ...edit, slideId: undefined, authorOnly: true }))] : [];
      })),
      modernCommentEdits: filterSlideEdits(ast.modernCommentEdits ?? [], slide.id),
      chartDataEdits: filterSlideEdits(ast.chartDataEdits, slide.id),
    }),
    changed: true,
    changedNodeIds: Object.freeze(['pptx:presentation:slides', slideNodeId, ...dependentNodes]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'delete',
      impacts: Object.freeze(removal.impacts.map(item => Object.freeze(item))),
      nodeId: slideNodeId,
      parentNodeId: 'pptx:presentation:slides',
      position,
    })]),
    inverse: Object.freeze({
      kind: 'presentation.restoreSlideSnapshot',
      slide,
      position,
    }),
  });
}

function allocateSlideId(ast: PresentationSnapshot) {
  // A dangling section reference must not silently acquire a newly inserted slide.
  return allocatePptxNativeId([
    ...ast.presentation.slides.map(({ id }: { id: string }) => id),
    ...ast.presentation.sections.flatMap((section) => section.slideIds),
    ...ast.retiredIdentities.slides,
  ], 256, PPTX_MAX_SLIDE_ID);
}

function decorateElements(elements: readonly PresentationDrawing[], slideId: string): readonly PresentationDrawing[] {
  return Object.freeze(elements.map((element) => Object.freeze({
    ...element,
    ...(element.children ? { children: decorateElements(element.children, slideId) } : {}),
    meta: createNodeMeta({
      nodeId: `pptx:shape:${slideId}:${element.id}`,
      dirtyState: 'created',
      extensionSlots: [],
    }),
  })));
}

function filterSlideEdits<T extends {slideId?: string}>(edits: readonly T[], slideId: string) {
  return Object.freeze(edits.filter((edit) => edit.slideId !== slideId));
}

function deepFreeze<T>(value: T): T {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return value;
  for (const key in value) if (Object.hasOwn(value, key)) deepFreeze(value[key]);
  return Object.freeze(value);
}

function addDirtyField(current: PresentationSnapshot['dirtyFields'] = {}, nodeId: string, field: string) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), field])]),
  });
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta>) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}
