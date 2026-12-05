// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/slideLifecycle.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  inheritedPptxSlideElements,
  pptxPartReference,
} from '../presentation/presentationModel.js';
import { copiedPptxCommentId } from '../presentation/modernCommentCopies.js';
import { allocatePptxNativeId, PPTX_MAX_SLIDE_ID } from './nodeIdentity.js';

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
  const layout = command.layoutPartPath
    ? ast.presentation.layouts.find(({ partPath }) => partPath === command.layoutPartPath)
    : ast.presentation.layouts[0];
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
  const preceding = slides[position - 1] ?? slides[position];
  const section = ast.presentation.sections.find(item => item.slideIds.includes(preceding?.id));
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

export function duplicatePptxAstSlide(ast, command) {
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
  const sourceHasPendingEdits = (ast.dirtyFields[sourceNodeId]?.length ?? 0) > 0
    || ast.dirtyNodeIds.some((nodeId) => nodeId.startsWith(`pptx:shape:${source.id}:`))
    || ast.commentEdits.some((edit) => edit.slideId === source.id);
  if (sourceHasPendingEdits) return undefined;

  const slideId = allocateSlideId(ast);
  const name = command.name ?? `${source.name} (Copy)`;
  const partPath = `ppt/slides/__created-${slideId}.xml`;
  const copy = Object.freeze({
    ...deepFreeze(structuredClone(source)),
    id: slideId,
    relationshipId: undefined,
    partPath,
    name,
    directElements: deepFreeze(structuredClone(source.directElements ?? [])),
    elements: decorateElements(deepFreeze(structuredClone(source.elements)), slideId),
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
        anchor: copy.anchor?.slideId === source.id ? Object.freeze({ ...copy.anchor, slideId }) : copy.anchor,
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
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      ...(ast.textBodiesBySlide?.[source.id] ? {
        textBodiesBySlide: Object.freeze({ ...ast.textBodiesBySlide, [slideId]: ast.textBodiesBySlide[source.id] }),
      } : {}),
      ...(ast.mediaSourcesBySlide?.[source.id] ? {
        mediaSourcesBySlide: Object.freeze({ ...ast.mediaSourcesBySlide, [slideId]: ast.mediaSourcesBySlide[source.id] }),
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

export function deletePptxAstSlide(ast, command) {
  if (ast.presentation.slides.length <= 1) throw new Error('PPTX presentation must retain at least one slide');
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) {
    throw new TypeError('slideId must be non-empty text');
  }
  const position = ast.presentation.slides.findIndex(({ id }) => id === command.slideId);
  if (position < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[position];
  if (ast.commentEdits.some((edit) => edit.slideId === slide.id)) return undefined;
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
      tableEdits: filterSlideEdits(ast.tableEdits, slide.id),
      commentEdits: filterSlideEdits(ast.commentEdits, slide.id),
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
