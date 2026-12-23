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
const sectionRosterNode = 'pptx:presentation:sections';

function destinationSection(sections: any[], sectionId: string | undefined, neighboringSlideId: any) {
  if (sectionId === undefined) return sections.find(section => section.slideIds.includes(neighboringSlideId));
  if (sectionId === null) return undefined;
  const target = sections.find(section => section.id === sectionId);
  if (!target) throw new Error(`PPTX section was not found: ${sectionId}`);
  return target;
}

// Check only the placement of the inserted block. Imported decks may already
// contain gaps which an unrelated edit must not repair or reject.
function assertSectionPlacement(sections: any[], slides: any[], position: number, count: number, target: Record<string, any>) {
  if (!sections.length) return;
  const left = slides[position - 1]?.id, right = slides[position + count]?.id;
  if (!target) {
    if (sections.some(section => section.slideIds.includes(left) && section.slideIds.includes(right))) {
      throw new RangeError('PPTX unassigned slides cannot split a section');
    }
    return;
  }
  if (target.slideIds.includes(left) || target.slideIds.includes(right)) return;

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

function assignSlidesToSection(sections: any[], orderedSlides: any, movedIds: Set<string>, destination: Record<string, any>, position: number) {
  let changed = false;
  const updated = sections.map(section => {
    const slideIds = section.slideIds.filter((id: string) => !movedIds.has(id));
    if (section === destination) {
      const index = slideIds.indexOf(orderedSlides[position - 1]?.id);
      const next = slideIds.indexOf(orderedSlides[position + movedIds.size]?.id);
      const offset = index >= 0 ? index + 1 : next >= 0 ? next : slideIds.length;
      slideIds.splice(offset, 0, ...orderedSlides.slice(position, position + movedIds.size).map((slide: Record<string, any>) => slide.id));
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
  const ids = single ? [command.slideId] : command.slideIds;
  if (!Array.isArray(ids) || !ids.length || ids.some(id => typeof id !== 'string' || !id)) {
    throw new TypeError('PPTX slide moves require at least one slide ID');
  }
  const moving = new Set(ids);
  if (moving.size !== ids.length) throw new TypeError('PPTX slide moves require distinct slide IDs');
  const positions = new Map(slides.map((slide: Record<string, any>, index: number) => [slide.id, index]));
  for (const id of moving) if (!positions.has(id)) throw new Error(`PPTX slide was not found: ${id}`);
  const limit = slides.length - Number(single);
  if (!Number.isSafeInteger(command.position) || command.position < 0 || command.position > limit) {
    throw new TypeError(`PPTX slide position must be between 0 and ${limit}`);
  }
  const previousPosition = positions.get(ids[0]);
  if (single && previousPosition === command.position && command.sectionId === undefined) return { ast, changed: false };
  // Single-slide callers use a final index. Dragging a selection supplies the gap in the original order.
  const insertion = single ? command.position
    : slides.slice(0, command.position).filter((slide: Record<string, any>) => !moving.has(slide.id)).length;
  const ordered = slides.filter((slide: Record<string, any>) => !moving.has(slide.id));
  ordered.splice(insertion, 0, ...slides.filter((slide: Record<string, any>) => moving.has(slide.id)));
  const destination = destinationSection(sections, command.sectionId, (slides[command.position] ?? slides.at(-1))?.id);
  const orderChanged = ordered.some((slide: any, index: number) => slide !== slides[index]);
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
    structuralChanges: Object.freeze(ordered.flatMap((slide: Record<string, any>, index: number) => moving.has(slide.id) ? [Object.freeze({
      kind: 'move', nodeId: `pptx:slide:${slide.id}`,
      before: positions.get(slide.id), after: index,
      beforeSectionId: sections.find((section: Record<string, any>) => section.slideIds.includes(slide.id))?.id,
      afterSectionId: destination?.id,
    })] : [])),
    inverse: Object.freeze(single && command.sectionId === undefined
      ? { kind: command.kind, slideId: ids[0], position: previousPosition }
      : { kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

// Choose the same vacant sibling as the lifecycle writer, including parts
// which exist in the OPC source without being in the slide list. A deletion
// in this transaction frees its slot for subsequent additions.
function nextSlidePart(ast: PresentationSnapshot, source: string | undefined = undefined) {
  const directory = source ? path.dirname(source) : path.join(path.dirname(ast.presentation.partPath), 'slides');
  const extension = source ? path.extname(source) || '.xml' : '.xml';
  const occupied = new Set(ast.source.parts.map((part: Record<string, any>) => part.partPath));
  for (const edit of ast.structuralEdits) {
    if (edit.kind === 'presentation.deleteSlide') occupied.delete(edit.removedPart);
    if (edit.kind === 'presentation.importSlides') for (const part of edit.parts) occupied.add(part.partPath);
  }
  for (const slide of ast.presentation.slides) occupied.add(slide.partPath);
  for (let index = 1; ; index++) {
    const part = path.join(directory, 'slide' + index + extension);
    if (!occupied.has(part)) return part;
  }
}

function insertSlide(presentation: Record<string, any>, slide: PresentationSlide, position: number, sectionId: string) {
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
  if (!Number.isSafeInteger(position) || position < 0 || position > slides.length) {
    throw new TypeError(`PPTX slide insertion position must be between 0 and ${slides.length}: ${position}`);
  }
  if (command.name !== undefined && (typeof command.name !== 'string' || command.name.length === 0)) {
    throw new TypeError('name must be non-empty text');
  }
  const active = slides[position - 1] ?? slides[position];
  const layouts = ast.presentation.layouts;
  const sameMaster = (layout: Record<string, any>) => active?.master && layout.master?.partPath === active.master.partPath;
  const layout = command.layoutPartPath
    ? layouts.find(({ partPath }: Record<string, any>) => partPath === command.layoutPartPath)
    : layouts.find((item: Record<string, any>) => item.type === 'blank' && sameMaster(item))
      ?? layouts.find((item: Record<string, any>) => item.type === 'blank') ?? layouts.find(sameMaster) ?? layouts[0];
  if (!layout) throw new Error('PPTX cannot add a slide without an available slide layout');
  const master = layout.master
    ? ast.presentation.masters.find(({ partPath }: Record<string, any>) => partPath === layout.master.partPath)
    : undefined;
  const slideId = allocateSlideId(ast);
  const name = command.name ?? `Slide ${slides.length + 1}`;
  const inheritedBackground = layout.background ?? master?.background ?? DEFAULT_BACKGROUND;
  const emptyElements = Object.freeze([]);
  const slide = Object.freeze({
    id: slideId,
    relationshipId: undefined,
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
      partPath: undefined,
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

export function duplicatePptxAstSlide(ast: PresentationSnapshot, command: PresentationEdit, copyTextBodies: (...args: any[]) => any) {
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) {
    throw new TypeError('slideId must be non-empty text');
  }
  const source = ast.presentation.slides.find(({ id }: { id: string }) => id === command.slideId);
  if (!source) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const position = command.position ?? ast.presentation.slides.length;
  if (!Number.isSafeInteger(position) || position < 0 || position > ast.presentation.slides.length) {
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
  let creationId: any;
  if (source.creationId !== undefined) {
    const used = new Set(ast.presentation.slides.map((slide: Record<string, any>) => slide.creationId));
    do { creationId = randomInt(0x1_0000_0000); } while (used.has(creationId));
  }
  const partPath = nextSlidePart(ast, source.partPath);
  const chartParts = new Map(ast.shapeStructureEdits.filter((edit: Record<string, any>) => edit.kind === 'insertChart' && edit.slideId === source.id)
    .map((edit: Record<string, any>) => [edit.shapeId, allocatePptxChartParts(ast.source, slideId, edit.shapeId)]));
  const diagramParts = new Map(ast.shapeStructureEdits.filter((edit: Record<string, any>) => edit.kind === 'insertDiagram' && edit.slideId === source.id)
    .map((edit: Record<string, any>) => [edit.shapeId, allocatePptxDiagramParts(ast.source, slideId, edit.shapeId)]));
  const drawingCreationIds = pptxDictionary<string>();
  const rebaseDrawings = (drawings: readonly any[]): any => drawings.map(drawing => {
    if (drawing.drawingCreationId) {
      const drawingCreationId = drawingCreationIds[drawing.id] ??= newPptxDrawingId();
      drawing = { ...drawing, drawingCreationId };
    }
    // The lifecycle writer clones every chart and its workbook into a private
    // part graph. Do not include this pending copy in the original's owners.
    if (drawing.type === 'chart' && drawing.sourceWorkbook?.kind === 'embedded') {
      drawing = { ...drawing, detachedData: true };
    }
    const parts: Record<string, any> | undefined = chartParts.get(drawing.id) as Record<string, any> | undefined;
    const diagram = diagramParts.get(drawing.id);
    const children = drawing.children ? rebaseDrawings(drawing.children) : undefined;
    return parts ? { ...drawing, partPath: parts.chartPart,
      sourceWorkbook: { ...drawing.sourceWorkbook, partPath: parts.workbookPart } }
      : diagram && drawing.diagramMarkup ? { ...drawing, diagram: { ...drawing.diagram, parts: diagram },
        diagramMarkup: rebasePptxCreatedDiagramMarkup(drawing.diagramMarkup,diagram as Parameters<typeof rebasePptxCreatedDiagramMarkup>[1]) }
      : children ? { ...drawing, children } : drawing;
  });
  const { inferredName: _inferredName, ...sourceFields } = source;
  const copy = Object.freeze({
    // The source is immutable. In particular, the theme retains the
    // master's font-scheme identity (including any layout overrides).
    ...sourceFields,
    ...(creationId !== undefined ? { creationId } : {}),
    id: slideId,
    relationshipId: undefined,
    partPath,
    name,
    directElements: deepFreeze(structuredClone(rebaseDrawings(source.directElements ?? []))),
    elements: decorateElements(deepFreeze(structuredClone(rebaseDrawings(source.elements))), slideId),
    comments: Object.freeze(source.comments.map((comment: Record<string, any>) => Object.freeze({
      ...deepFreeze(structuredClone(comment)),
      partPath: undefined,
      meta: createNodeMeta({
        nodeId: `pptx:comment:${slideId}:${comment.authorId}:${comment.id}`,
        dirtyState: 'created',
        extensionSlots: [],
      }),
    }))),
    modernComments: Object.freeze(source.modernComments.map((comment: number) => {
      const copy = deepFreeze(structuredClone(comment));
      const commentId = copiedPptxCommentId(copy.id, slideId);
      return Object.freeze({
        ...copy,
        id: commentId,
        anchor: copyPptxModernCommentAnchor(copy.anchor, source.id, slideId, creationId),
        partPath: undefined,
        meta: createNodeMeta({ nodeId: `pptx:modern-comment:${slideId}:${commentId}`, dirtyState: 'created', extensionSlots: [] }),
        replies: Object.freeze(copy.replies.map((reply: Record<string, any>) => {
          const replyId = copiedPptxCommentId(reply.id, slideId);
          return Object.freeze({ ...reply, id: replyId,
            meta: createNodeMeta({ nodeId: `pptx:modern-reply:${slideId}:${replyId}`, dirtyState: 'created', extensionSlots: [] }) });
        })),
      });
    })),
    notes: Object.freeze({
      ...deepFreeze(structuredClone(source.notes)),
      partPath: undefined,
    }),
    meta: createNodeMeta({
      nodeId: `pptx:slide:${slideId}`,
      dirtyState: 'created',
      extensionSlots: [],
    }),
  });
  const { slides, sections, sectionNodes } = insertSlide(ast.presentation, copy, position, command.sectionId);
  const nodeId = `pptx:slide:${slideId}`;
  const rootMeta = dirtyNodeMeta(ast.meta);
  const snapshot = captureCopiedSlideChanges(ast, source, copy, chartParts, diagramParts as Parameters<typeof captureCopiedSlideChanges>[4]);
  const mediaSources = copyPptxMediaSources(ast as Parameters<typeof copyPptxMediaSources>[0], source);
  const textBodies = copyTextBodies(ast, source);
  const textPictures = snapshot?.textPictureAssets;
  const authoredShapeIds = ast.authoredShapeIdsBySlide?.[source.id];
  const authoredGroupShapeIds = ast.authoredGroupShapeIdsBySlide?.[source.id];
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      ...(ast.textLinks?.[source.id] ? { textLinks: { ...ast.textLinks, [slideId]: ast.textLinks[source.id] } } : {}),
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
      ...(ast.retiredIdentities.shapes[source.id]?.length ? {
        retiredIdentities: Object.freeze({
          ...ast.retiredIdentities,
          shapes: Object.freeze({ ...ast.retiredIdentities.shapes, [slideId]: ast.retiredIdentities.shapes[source.id] }),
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
function captureCopiedSlideChanges(ast: PresentationSnapshot, source: Record<string, any>, copy: Record<string, any>, chartParts: Map<any, any>, diagramParts: Map<string, any>) {
  const shapePrefix = `pptx:shape:${source.id}:`;
  const slideNodeId = `pptx:slide:${source.id}`;
  const dirtyFields = Object.freeze(Object.fromEntries(Object.entries(ast.dirtyFields).flatMap(([nodeId, fields]) => {
    if (nodeId === slideNodeId) return [[`pptx:slide:${copy.id}`, fields]];
    if (nodeId.startsWith(shapePrefix)) return [[`pptx:shape:${copy.id}:${nodeId.slice(shapePrefix.length)}`, fields]];
    return [];
  })));
  const editsOnCopy = (edits: any[]) => Object.freeze((edits ?? []).filter(edit => edit.slideId === source.id)
    .map(edit => Object.freeze({ ...edit, slideId: copy.id })));
  const shapeStructureEdits = Object.freeze(editsOnCopy(ast.shapeStructureEdits).map(edit => edit.kind === 'insertChart'
    ? Object.freeze({ ...edit, ...(chartParts.get(edit.shapeId) ?? allocatePptxChartParts(ast.source, copy.id, edit.shapeId)) })
    : edit.kind === 'insertDiagram' ? Object.freeze({ ...edit,
      markup: rebasePptxCreatedDiagramMarkup(edit.markup,diagramParts.get(edit.shapeId)) })
    : edit));
  const tableEdits = editsOnCopy(ast.tableEdits);
  const commentEdits = editsOnCopy(ast.commentEdits);
  const modernCommentEdits = copyPptxModernCommentChanges(ast.modernCommentEdits, source.id, copy.id, copy.creationId);
  const chartDataEdits = editsOnCopy(ast.chartDataEdits);
  const drawingEffectEdits = editsOnCopy(ast.drawingEffectEdits);
  const mediaChanges = ast.mediaResourceChanges?.[source.id];
  const dirtyNodeIds = Object.freeze(Object.keys(dirtyFields));
  const textPictureAssets = Object.freeze(Object.fromEntries(Object.entries(ast.textPictureAssets ?? {})
    .filter(([, asset]) => (asset as { slideIds: any }).slideIds.includes(source.id))
    .map(([part, asset]) => [part, Object.freeze({
      ...asset as Record<string, unknown>, slideIds: Object.freeze([...(asset as { slideIds: any }).slideIds, copy.id]),
    })])));
  if (!dirtyNodeIds.length && !shapeStructureEdits.length && !tableEdits.length && !commentEdits.length
    && !modernCommentEdits.length && !chartDataEdits.length && !drawingEffectEdits.length && !mediaChanges
    && !Object.keys(textPictureAssets).length) return undefined;
  const mediaPaths = new Set(Object.values(mediaChanges ?? {}).flatMap(change =>
    [(change as { source: any }).source, (change as { poster: any }).poster, ...((change as { captions: any }).captions ?? [])].filter(Boolean).map(link => link.resourceId)));
  const picturePaths = new Set<string>();
  const addPictures = (shapes: any[]) => {
    for (const shape of shapes) {
      if (shape.fill?.kind === 'image') picturePaths.add(shape.fill.partPath);
      if (shape.children) addPictures(shape.children);
    }
  };
  addPictures(copy.elements);
  if (copy.directBackground?.fill?.kind === 'image') picturePaths.add(copy.directBackground.fill.partPath);
  const pick = (assets: any, paths: Set<string>) => Object.freeze(Object.fromEntries(Object.entries(assets ?? {})
    .filter(([path]) => paths.has(path))));
  return Object.freeze({
    presentation: Object.freeze({ slides: Object.freeze([copy]) }),
    dirtyFields, dirtyNodeIds,
    shapeStructureEdits, tableEdits, commentEdits, modernCommentEdits, chartDataEdits, drawingEffectEdits,
    textBodiesBySlide: Object.freeze({ [copy.id]: ast.textBodiesBySlide?.[source.id] }),
    textLinks: { [copy.id]: ast.textLinks?.[source.id] },
    textPictureAssets,
    pictureFillAssets: pick(ast.pictureFillAssets, picturePaths),
    mediaResourceChanges: Object.freeze({ [copy.id]: mediaChanges }),
    mediaAssets: pick(ast.mediaAssets, mediaPaths),
    transitionSoundAssets: pick(ast.transitionSoundAssets,
      new Set(copy.transitionMarkup?.relationships.map(({ resolvedTarget }: Record<string, any>) => resolvedTarget))),
  });
}

export function deletePptxAstSlide(ast: PresentationSnapshot, command: PresentationEdit) {
  if (ast.presentation.slides.length <= 1) throw new Error('PPTX presentation must retain at least one slide');
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) {
    throw new TypeError('slideId must be non-empty text');
  }
  const position = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (position < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[position]!;
  const removal = pptxSlideRemoval(ast.presentation as Parameters<typeof pptxSlideRemoval>[0], slide as Parameters<typeof pptxSlideRemoval>[1]);
  if (!removal.allowed) {
    const first = removal.blocked[0]!;
    throw new Error(`Cannot delete PPTX slide ${slide.id}: ${first.reason} (${first.source} ${first.id}${first.shapeId ? '/' + first.shapeId : ''}, ${removal.blocked.length} blocked)`);
  }
  const {pkg,retired} = removeCustomXmlOwner(ast.presentation.package,slide.partPath,slide.notes?.partPath);
  const showNode = 'pptx:presentation:show-properties';
  const dependentNodes = removal.range ? [showNode] : [];
  const slides = ast.presentation.slides.filter(({ id }: { id: string }) => id !== slide.id);
  const sections = Object.freeze(ast.presentation.sections.map((section: Record<string, any>) => Object.freeze({
    ...section,
    slideIds: Object.freeze(section.slideIds.filter((slideId: string) => slideId !== slide.id)),
  })));
  const customShows = Object.freeze(ast.presentation.customShows.map((show: Record<string, any>) => Object.freeze({
    ...show,
    slideIds: Object.freeze(show.slideIds.filter((slideId: string) => slideId !== slide.id)),
    relationshipIds: Object.freeze(show.relationshipIds.filter((relationshipId: string) =>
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
      ...(retired.length && ast.customXmlEdits ? { customXmlEdits: ast.customXmlEdits.filter((edit: Record<string, any>) =>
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
      commentEdits: Object.freeze(ast.commentEdits.flatMap((edit: Record<string, any>) => {
        if (edit.slideId !== slide.id) return [edit];
        return edit.kind === 'presentation.addComment'
          ? [Object.freeze({ ...edit, slideId: undefined, authorOnly: true })] : [];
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
    ...ast.presentation.sections.flatMap((section: Record<string, any>) => section.slideIds),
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

function filterSlideEdits(edits: any[], slideId: string) {
  return Object.freeze(edits.filter((edit) => edit.slideId !== slideId));
}

function deepFreeze(value: any) {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return value;
  for (const nested of Object.values(value)) deepFreeze(nested);
  return Object.freeze(value);
}

function addDirtyField(current: Record<string, any> = {}, nodeId: string, field: string) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), field])]),
  });
}

function dirtyNodeMeta(meta: Record<string, any>) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}
