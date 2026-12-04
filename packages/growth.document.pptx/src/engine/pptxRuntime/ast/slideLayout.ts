// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/slideLayout.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  inheritedPptxSlideElements,
  pptxPartReference,
  resolvePptxSlidePlaceholders,
} from '../presentation/presentationModel.js';

const DEFAULT_BACKGROUND = Object.freeze({
  kind: 'properties',
  fill: Object.freeze({ kind: 'solid', color: '#FFFFFF' }),
});

export function setPptxAstSlideLayout(ast, command) {
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) {
    throw new TypeError('slideId must be non-empty text');
  }
  if (typeof command.layoutPartPath !== 'string' || command.layoutPartPath.length === 0) {
    throw new TypeError('layoutPartPath must be non-empty text');
  }
  const slideIndex = ast.presentation.slides.findIndex(({ id }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  const layout = ast.presentation.layouts.find(({ partPath }) => partPath === command.layoutPartPath);
  if (!layout) throw new Error(`PPTX slide layout was not found: ${command.layoutPartPath}`);
  if (slide.layout?.partPath === layout.partPath) return noChange(ast);

  // Direct shape state and inherited placeholder state are intentionally separate.
  // Until every shape mutation also updates directElements, materialize those edits
  // before changing inheritance so an older layout can never overwrite user content.
  const shapeNodePrefix = `pptx:shape:${slide.id}:`;
  if (ast.dirtyNodeIds.some((nodeId) => nodeId.startsWith(shapeNodePrefix))) return undefined;

  const master = layout.master
    ? ast.presentation.masters.find(({ partPath }) => partPath === layout.master.partPath)
    : undefined;
  const directElements = slide.directElements ?? slide.elements;
  const elements = decorateElements(resolvePptxSlidePlaceholders(
    directElements,
    layout.elements ?? [],
    master?.elements ?? [],
  ), slide);
  const inheritedElements = inheritedPptxSlideElements(
    layout,
    master,
    slide.showMasterShapes,
  );
  const inheritedBackground = layout.background ?? master?.background ?? DEFAULT_BACKGROUND;
  const inheritedBackgroundOrigin = layout.background ? 'layout' : master?.background ? 'master' : 'default';
  const nodeId = `pptx:slide:${slide.id}`;
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide,
    layout: pptxPartReference(layout),
    ...(master ? { master: pptxPartReference(master) } : {}),
    ...(master?.theme ? { theme: master.theme } : {}),
    elements,
    inheritedElements,
    inheritedBackground,
    inheritedBackgroundOrigin,
    background: slide.directBackground ?? inheritedBackground,
    backgroundOrigin: slide.directBackground ? 'slide' : inheritedBackgroundOrigin,
    meta: dirtyNodeMeta(slide.meta),
  });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        slides: Object.freeze(slides),
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: addDirtyField(ast.dirtyFields, nodeId, 'layout'),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property',
      nodeId,
      property: 'layout',
      before: slide.layout,
      after: pptxPartReference(layout),
    })]),
    inverse: Object.freeze({
      kind: 'presentation.setSlideLayout',
      slideId: slide.id,
      layoutPartPath: slide.layout.partPath,
    }),
  });
}

function decorateElements(elements, slide) {
  return Object.freeze(elements.map((element) => Object.freeze({
    ...element,
    ...(element.children ? { children: decorateElements(element.children, slide) } : {}),
    meta: cleanNodeMeta(`pptx:shape:${slide.id}:${element.id}`, `${slide.partPath}#shape=${element.id}`),
  })));
}

function addDirtyField(current = {}, nodeId, field) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), field])]),
  });
}

function cleanNodeMeta(nodeId, locator) {
  return createNodeMeta({
    nodeId,
    sourceAnchor: { containerId: 'pptx-package', locator },
    dirtyState: 'clean',
    extensionSlots: [],
  });
}

function dirtyNodeMeta(meta) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
