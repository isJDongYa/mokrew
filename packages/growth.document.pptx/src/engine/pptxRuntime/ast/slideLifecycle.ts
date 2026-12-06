// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/slideLifecycle.mjs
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

export function addPptxAstSlide(ast, command) {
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
  const sameMaster = layout => active?.master && layout.master?.partPath === active.master.partPath;
  const layout = command.layoutPartPath
    ? layouts.find(({ partPath }) => partPath === command.layoutPartPath)
    : layouts.find(item => item.type === 'blank' && sameMaster(item))
      ?? layouts.find(item => item.type === 'blank') ?? layouts.find(sameMaster) ?? layouts[0];
  if (!layout) throw new Error('PPTX cannot add a slide without an available slide layout');
  const master = layout.master
    ? ast.presentation.masters.find(({ partPath }) => partPath === layout.master.partPath)
    : undefined;
  const slideId = allocateSlideId(ast);
  const name = command.name ?? `Slide ${slides.length + 1}`;
  const inheritedBackground = layout.background ?? master?.background ?? DEFAULT_BACKGROUND;
  const emptyElements = Object.freeze([]);
  const slide = Object.freeze({
    id: slideId,
    relationshipId: undefined,
    partPath: `ppt/slides/__created-${slideId}.xml`,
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
  const nextSlides = [...slides];
  nextSlides.splice(position, 0, slide);
  const section = ast.presentation.sections.find(item => item.slideIds.includes(active?.id));
  const sections = section ? Object.freeze(ast.presentation.sections.map(item => item === section
    ? Object.freeze({ ...item, slideIds: Object.freeze(nextSlides.filter(candidate => candidate === slide || item.slideIds.includes(candidate.id)).map(candidate => candidate.id)) })
    : item)) : ast.presentation.sections;
  const sectionNodes = section ? ['pptx:presentation:sections'] : [];
  const nodeId = `pptx:slide:${slideId}`;
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        slides: Object.freeze(nextSlides),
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

export function duplicatePptxAstSlide(ast, command, copyTextBodies) {
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) {
    throw new TypeError('slideId must be non-empty text');
  }
  const source = ast.presentation.slides.find(({ id }) => id === command.slideId);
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
  const name = command.name ?? `${source.name} (Copy)`;
  const partPath = `ppt/slides/__created-${slideId}.xml`;
  const chartParts = new Map(ast.shapeStructureEdits.filter(edit => edit.kind === 'insertChart' && edit.slideId === source.id)
    .map(edit => [edit.shapeId, allocatePptxChartParts(ast.source, slideId, edit.shapeId)]));
  const diagramParts = new Map(ast.shapeStructureEdits.filter(edit => edit.kind === 'insertDiagram' && edit.slideId === source.id)
    .map(edit => [edit.shapeId, allocatePptxDiagramParts(ast.source, slideId, edit.shapeId)]));
  const rebaseDrawings = drawings => drawings.map(drawing => {
    const parts = chartParts.get(drawing.id);
    const diagram = diagramParts.get(drawing.id);
    const children = drawing.children ? rebaseDrawings(drawing.children) : undefined;
    return parts ? { ...drawing, partPath: parts.chartPart,
      sourceWorkbook: { ...drawing.sourceWorkbook, partPath: parts.workbookPart } }
      : diagram && drawing.diagramMarkup ? { ...drawing, diagram: { ...drawing.diagram, parts: diagram },
        diagramMarkup: rebasePptxCreatedDiagramMarkup(drawing.diagramMarkup,diagram) }
      : children ? { ...drawing, children } : drawing;
  });
  const copy = Object.freeze({
    ...deepFreeze(structuredClone(source)),
    id: slideId,
    relationshipId: undefined,
    partPath,
    name,
    directElements: deepFreeze(structuredClone(rebaseDrawings(source.directElements ?? []))),
    elements: decorateElements(deepFreeze(structuredClone(rebaseDrawings(source.elements))), slideId),
    comments: Object.freeze(source.comments.map((comment) => Object.freeze({
      ...deepFreeze(structuredClone(comment)),
      partPath: undefined,
      meta: createNodeMeta({
        nodeId: `pptx:comment:${slideId}:${comment.authorId}:${comment.id}`,
        dirtyState: 'created',
        extensionSlots: [],
      }),
    }))),
    modernComments: Object.freeze(source.modernComments.map((comment) => {
      const copy = deepFreeze(structuredClone(comment));
      const commentId = copiedPptxCommentId(copy.id, slideId);
      return Object.freeze({
        ...copy,
        id: commentId,
        anchor: copyPptxModernCommentAnchor(copy.anchor, source.id, slideId),
        partPath: undefined,
        meta: createNodeMeta({ nodeId: `pptx:modern-comment:${slideId}:${commentId}`, dirtyState: 'created', extensionSlots: [] }),
        replies: Object.freeze(copy.replies.map(reply => {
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
  const slides = [...ast.presentation.slides];
  slides.splice(position, 0, copy);
  const sections = duplicateSectionMembership(ast.presentation.sections, source.id, slideId);
  const nodeId = `pptx:slide:${slideId}`;
  const rootMeta = dirtyNodeMeta(ast.meta);
  const snapshot = captureCopiedSlideChanges(ast, source, copy, chartParts, diagramParts);
  const mediaSources = copyPptxMediaSources(ast, source);
  const textBodies = copyTextBodies(ast, source);
  const textPictures = snapshot?.textPictureAssets;
  const authoredShapeIds = ast.authoredShapeIdsBySlide?.[source.id];
  const authoredGroupShapeIds = ast.authoredGroupShapeIdsBySlide?.[source.id];
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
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
        slides: Object.freeze(slides),
        slideCount: slides.length,
        sections,
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId, 'pptx:presentation:slides'])]),
      dirtyFields: addDirtyField(ast.dirtyFields, 'pptx:presentation:slides', 'children'),
      structuralEdits: Object.freeze([
        ...ast.structuralEdits,
        Object.freeze({
          kind: 'presentation.duplicateSlide',
          allocatedSlideId: slideId,
          slideId: source.id,
          position,
          name,
          ...(snapshot ? { snapshot } : {}),
        }),
      ]),
    }),
    changed: true,
    changedNodeIds: Object.freeze(['pptx:presentation:slides', nodeId]),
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
function captureCopiedSlideChanges(ast, source, copy, chartParts, diagramParts) {
  const shapePrefix = `pptx:shape:${source.id}:`;
  const slideNodeId = `pptx:slide:${source.id}`;
  const dirtyFields = Object.freeze(Object.fromEntries(Object.entries(ast.dirtyFields).flatMap(([nodeId, fields]) => {
    if (nodeId === slideNodeId) return [[`pptx:slide:${copy.id}`, fields]];
    if (nodeId.startsWith(shapePrefix)) return [[`pptx:shape:${copy.id}:${nodeId.slice(shapePrefix.length)}`, fields]];
    return [];
  })));
  const editsOnCopy = edits => Object.freeze((edits ?? []).filter(edit => edit.slideId === source.id)
    .map(edit => Object.freeze({ ...edit, slideId: copy.id })));
  const shapeStructureEdits = Object.freeze(editsOnCopy(ast.shapeStructureEdits).map(edit => edit.kind === 'insertChart'
    ? Object.freeze({ ...edit, ...(chartParts.get(edit.shapeId) ?? allocatePptxChartParts(ast.source, copy.id, edit.shapeId)) })
    : edit.kind === 'insertDiagram' ? Object.freeze({ ...edit,
      markup: rebasePptxCreatedDiagramMarkup(edit.markup,diagramParts.get(edit.shapeId)) })
    : edit));
  const tableEdits = editsOnCopy(ast.tableEdits);
  const commentEdits = editsOnCopy(ast.commentEdits);
  const modernCommentEdits = copyPptxModernCommentChanges(ast.modernCommentEdits, source.id, copy.id);
  const chartDataEdits = editsOnCopy(ast.chartDataEdits);
  const drawingEffectEdits = editsOnCopy(ast.drawingEffectEdits);
  const mediaChanges = ast.mediaResourceChanges?.[source.id];
  const dirtyNodeIds = Object.freeze(Object.keys(dirtyFields));
  const textPictureAssets = Object.freeze(Object.fromEntries(Object.entries(ast.textPictureAssets ?? {})
    .filter(([, asset]) => asset.slideIds.includes(source.id))
    .map(([part, asset]) => [part, Object.freeze({
      ...asset, slideIds: Object.freeze([...asset.slideIds, copy.id]),
    })])));
  if (!dirtyNodeIds.length && !shapeStructureEdits.length && !tableEdits.length && !commentEdits.length
    && !modernCommentEdits.length && !chartDataEdits.length && !drawingEffectEdits.length && !mediaChanges
    && !Object.keys(textPictureAssets).length) return undefined;
  const mediaPaths = new Set(Object.values(mediaChanges ?? {}).flatMap(change =>
    [change.source, change.poster, ...(change.captions ?? [])].filter(Boolean).map(link => link.resourceId)));
  const picturePaths = new Set();
  const addPictures = shapes => {
    for (const shape of shapes) {
      if (shape.fill?.kind === 'image') picturePaths.add(shape.fill.partPath);
      if (shape.children) addPictures(shape.children);
    }
  };
  addPictures(copy.elements);
  if (copy.directBackground?.fill?.kind === 'image') picturePaths.add(copy.directBackground.fill.partPath);
  const pick = (assets, paths) => Object.freeze(Object.fromEntries(Object.entries(assets ?? {})
    .filter(([path]) => paths.has(path))));
  return Object.freeze({
    presentation: Object.freeze({ slides: Object.freeze([copy]) }),
    dirtyFields, dirtyNodeIds,
    shapeStructureEdits, tableEdits, commentEdits, modernCommentEdits, chartDataEdits, drawingEffectEdits,
    textBodiesBySlide: Object.freeze({ [copy.id]: ast.textBodiesBySlide?.[source.id] }),
    textPictureAssets,
    pictureFillAssets: pick(ast.pictureFillAssets, picturePaths),
    mediaResourceChanges: Object.freeze({ [copy.id]: mediaChanges }),
    mediaAssets: pick(ast.mediaAssets, mediaPaths),
    transitionSoundAssets: pick(ast.transitionSoundAssets,
      new Set(copy.transitionMarkup?.relationships.map(({ resolvedTarget }) => resolvedTarget))),
  });
}

export function deletePptxAstSlide(ast, command) {
  if (ast.presentation.slides.length <= 1) throw new Error('PPTX presentation must retain at least one slide');
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) {
    throw new TypeError('slideId must be non-empty text');
  }
  const position = ast.presentation.slides.findIndex(({ id }) => id === command.slideId);
  if (position < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[position];
  const slides = ast.presentation.slides.filter(({ id }) => id !== slide.id);
  const sections = Object.freeze(ast.presentation.sections.map((section) => Object.freeze({
    ...section,
    slideIds: Object.freeze(section.slideIds.filter((slideId) => slideId !== slide.id)),
  })));
  const customShows = Object.freeze(ast.presentation.customShows.map((show) => Object.freeze({
    ...show,
    slideIds: Object.freeze(show.slideIds.filter((slideId) => slideId !== slide.id)),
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
      }),
      dirtyNodeIds: Object.freeze([...new Set([
        ...ast.dirtyNodeIds.filter((nodeId) => nodeId !== slideNodeId && !nodeId.startsWith(shapeNodePrefix)),
        'pptx:presentation:slides',
      ])]),
      dirtyFields: addDirtyField(dirtyFields, 'pptx:presentation:slides', 'children'),
      structuralEdits: Object.freeze([
        ...ast.structuralEdits,
        Object.freeze({ kind: 'presentation.deleteSlide', slideId: slide.id }),
      ]),
      shapeStructureEdits: filterSlideEdits(ast.shapeStructureEdits, slide.id),
      drawingEffectEdits: filterSlideEdits(ast.drawingEffectEdits ?? [], slide.id),
      tableEdits: filterSlideEdits(ast.tableEdits, slide.id),
      commentEdits: Object.freeze(ast.commentEdits.flatMap(edit => {
        if (edit.slideId !== slide.id) return [edit];
        return edit.kind === 'presentation.addComment'
          ? [Object.freeze({ ...edit, slideId: undefined, authorOnly: true })] : [];
      })),
      modernCommentEdits: filterSlideEdits(ast.modernCommentEdits ?? [], slide.id),
      chartDataEdits: filterSlideEdits(ast.chartDataEdits, slide.id),
    }),
    changed: true,
    changedNodeIds: Object.freeze(['pptx:presentation:slides', slideNodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'delete',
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

function allocateSlideId(ast) {
  return allocatePptxNativeId([...ast.presentation.slides.map(({ id }) => id), ...ast.retiredIdentities.slides], 256, PPTX_MAX_SLIDE_ID);
}

function decorateElements(elements, slideId) {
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

function filterSlideEdits(edits, slideId) {
  return Object.freeze(edits.filter((edit) => edit.slideId !== slideId));
}

function duplicateSectionMembership(sections, sourceSlideId, newSlideId) {
  let inserted = false;
  return Object.freeze(sections.map((section) => {
    if (inserted) return section;
    const index = section.slideIds.indexOf(sourceSlideId);
    if (index < 0) return section;
    inserted = true;
    const slideIds = [...section.slideIds];
    slideIds.splice(index + 1, 0, newSlideId);
    return Object.freeze({ ...section, slideIds: Object.freeze(slideIds) });
  }));
}

function deepFreeze(value) {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return value;
  for (const nested of Object.values(value)) deepFreeze(nested);
  return Object.freeze(value);
}

function addDirtyField(current = {}, nodeId, field) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), field])]),
  });
}

function dirtyNodeMeta(meta) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}
