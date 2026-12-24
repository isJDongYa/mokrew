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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type {DesignPart} from '../presentation/presentationModel.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot, PresentationTheme } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { matchPptxSlot } from '../ast/placeholder.js';
import { pptxAuthoredElementsForLayout } from '../ast/slideLayout.js';
import { addPptxAstSlide } from '../ast/slideLifecycle.js';
import { createPptxSlidePlaceholderMarkup } from '../ast/drawingCreation.js';
import {
  inheritedPptxSlideElements, pptxPartReference, pptxSlideTextInheritance, projectPptxSlideTheme,
  resolvePptxSlidePlaceholders,
} from '../presentation/presentationModel.js';
import { pptxTableStyleThemeKey, projectPptxSchemeColors } from '../presentation/drawingModel.js';
import { copyPptxTextBodies, projectPptxLayoutMarkup } from './textRange.js';
import { addPptxAstDrawing } from './addDrawing.js';

const DEFAULT_BACKGROUND = Object.freeze({ kind: 'properties', fill: Object.freeze({ kind: 'solid', color: '#FFFFFF' }) });
const templateOnlyPlaceholders = new Set(['dt', 'ftr', 'hdr', 'sldNum']);

export function addPptxAstLayoutSlide(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  const added = addPptxAstSlide(ast, command);
  const layout = ast.presentation.layouts.find((item) => item.partPath === command.layoutPartPath);
  return addMissingLayoutPlaceholders(added, added.inverse.slideId, layout, sourceEntries);
}

type SlideLayoutChange = {
  ast: PresentationSnapshot;
  changed: boolean;
  changedNodeIds: readonly string[];
  structuralChanges: NonNullable<import('./changePlan.js').EditChange['structuralChanges']>;
  inverse: PresentationEdit;
};

function addMissingLayoutPlaceholders(result: SlideLayoutChange, slideId: string, layout: DesignPart | undefined, sourceEntries: OoxmlArchiveEntries) {
  const slide = result.ast.presentation.slides.find((item: PresentationSlide) => item.id === slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + slideId);
  const assigned = new Set<PresentationDrawing | undefined>();
  const match = (placeholder: PresentationDrawing['placeholder']) => {
    if (!placeholder) return undefined;
    const found = matchPptxSlot(placeholder, layout?.elements ?? [], (shape) => shape.placeholder, 'layout');
    if (found.ambiguous.length) throw new Error('Ambiguous PPTX layout placeholder: ' + found.ambiguous.map((shape) => shape.id).join(', '));
    return found.shape;
  };
  for (const shape of slide.directElements ?? slide.elements) {
    if (shape.placeholder && shape.placeholder.index !== 0xffffffff) assigned.add(match(shape.placeholder));
  }
  const slots = layout?.elements.filter((shape: PresentationDrawing) => shape.type === 'shape' && !shape.hidden && shape.placeholder
    && shape.placeholder.index !== 0xffffffff && !assigned.has(shape)
    && !templateOnlyPlaceholders.has(shape.placeholder.type)) ?? [];
  if (!slots.length) return result;
  let next = result.ast;
  const changedNodeIds = [...result.changedNodeIds];
  const structuralChanges = [...result.structuralChanges];
  for (const slot of slots) {
    match(slot.placeholder);
    const created = addPptxAstDrawing(next, { kind: 'presentation.addTextShape', slideId, ...optionalField('name', slot.name), ...optionalField('placeholder', slot.placeholder) },
      sourceEntries, createPptxSlidePlaceholderMarkup);
    if (!created) throw new Error('PPTX could not add placeholder: ' + slot.id);
    next = created.ast;
    changedNodeIds.push(...created.changedNodeIds);
    structuralChanges.push(...created.structuralChanges);
  }
  return Object.freeze({ ...result, ast: next, changedNodeIds: Object.freeze([...new Set(changedNodeIds)]),
    structuralChanges: Object.freeze(structuralChanges) });
}

export function setPptxAstSlideLayout(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  if (typeof command.slideId !== 'string' || command.slideId.length === 0) throw new TypeError('slideId must be non-empty text');
  if (typeof command.layoutPartPath !== 'string' || command.layoutPartPath.length === 0) {
    throw new TypeError('layoutPartPath must be non-empty text');
  }
  const { slides, layouts, masters } = ast.presentation;
  const index = slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  const slide = slides[index];
  if (!slide) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const layout = layouts.find(({ partPath }) => partPath === command.layoutPartPath);
  if (!layout) throw new Error(`PPTX slide layout was not found: ${command.layoutPartPath}`);
  if (command.resetColorMap !== undefined && typeof command.resetColorMap !== 'boolean') throw new TypeError('Expected a boolean for resetColorMap');
  const reset = command.resetColorMap && slide.themeSource?.mapping;
  const sameLayout = slide.layout?.partPath === layout.partPath;
  if (sameLayout && !reset) return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });

  const master = masters.find(({ partPath }) => partPath === layout.master?.partPath);
  const previousLayout = layouts.find(({ partPath }) => partPath === slide.layout?.partPath);
  const previousMaster = masters.find(({ partPath }) => partPath === slide.master?.partPath);
  const input = reset ? { ...slide, themeSource: Object.freeze(omitUndefined({
    ...slide.themeSource, mapping: undefined, useMasterMapping:true,
  })) } : slide;
  const { nextSlide, text, resources } = projectPptxSlideDesign(ast, input, layout, master, previousLayout, previousMaster, sourceEntries);
  const nodeId = `pptx:slide:${slide.id}`;
  const rootMeta = modified(ast.meta);
  const result = Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        slides: Object.freeze(slides.map((previous, position: number) => position === index
          ? Object.freeze({ ...nextSlide, meta: modified(slide.meta) }) : previous)),
      }),
      ...(text.native ? { textBodiesBySlide: Object.freeze({ ...ast.textBodiesBySlide, [slide.id]: text.native }) } : {}),
      ...(resources.size ? {
        resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, ...resources.keys()])].sort()),
        resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes,
          ...Object.fromEntries([...resources].filter((entry): entry is [string, string] => Boolean(entry[1]))) }),
      } : {}),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: Object.freeze({
        ...text.dirtyFields,
        [nodeId]: Object.freeze([...new Set([...(text.dirtyFields[nodeId] ?? []), 'layout', ...(reset ? ['colorMap'] : [])])]),
      }),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([
      ...(!sameLayout ? [Object.freeze({ kind:'property', nodeId, property:'layout', before:slide.layout, after:nextSlide.layout })] : []),
      ...(reset ? [Object.freeze({ kind:'property', nodeId, property:'colorMap', before:slide.theme?.colorMap, after:nextSlide.theme?.colorMap })] : []),
    ]),
    reportChangedParts: true,
    inverse: reset ? Object.freeze({ kind:'pptx.internal.restore',commandKind:command.kind }) : Object.freeze({ kind: 'presentation.setSlideLayout', slideId: slide.id, ...optionalField('layoutPartPath', slide.layout?.partPath) }),
  });
  if (sameLayout) return result;
  const filled = addMissingLayoutPlaceholders(result, slide.id, layout, sourceEntries);
  return filled === result ? result : Object.freeze({ ...filled,
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }) });
}

export function projectPptxSlideDesign(ast: PresentationSnapshot, slide: PresentationSlide, layout: DesignPart | undefined, master: DesignPart | undefined, previousLayout: DesignPart | undefined, previousMaster: DesignPart | undefined, sourceEntries: OoxmlArchiveEntries) {
  const { themes } = ast.presentation;
  const fallbackPart = slide.themeSource?.fallbackPart;
  const fallbackTheme = fallbackPart ? themes.find(({ partPath }) => partPath === fallbackPart) : undefined;
  const theme = projectPptxSlideTheme(slide.themeSource, layout, master, fallbackTheme);
  const authored = pptxAuthoredElementsForLayout(slide, previousLayout, previousMaster, ast.dirtyFields);
  const painted = projectSlidePaint(authored, slide.id, ast.dirtyFields, theme);
  const native = copyPptxTextBodies(ast, slide);
  const resources = new Map<string, string | undefined>();
  const addResource = (part: string, mime?: string) => { resources.set(part, mime); return part; };
  const markup = projectPptxLayoutMarkup(ast, slide, native, theme, sourceEntries, addResource);
  const text = refreshPptxLayoutText(ast, slide, native, painted, layout, master, markup.text);
  const inheritedBackground = layout?.background ?? master?.background ?? DEFAULT_BACKGROUND;
  const inheritedBackgroundOrigin = layout?.background ? 'layout' : master?.background ? 'master' : 'default';
  const nodeId = `pptx:slide:${slide.id}`;
  const directBackground = !ast.dirtyFields[nodeId]?.includes('background') && slide.themeSource?.background
    ? markup.background(slide.themeSource.background) : slide.directBackground;
  const layoutReference = layout && pptxPartReference(layout);
  const nextSlide = Object.freeze(omitUndefined({
    ...slide,
    layout: layoutReference,
    master: master && pptxPartReference(master),
    theme,
    tableStyleThemeKey: pptxTableStyleThemeKey(theme),
    directElements: text.elements,
    elements: resolvePptxSlidePlaceholders(text.elements, layout?.elements ?? [], master?.elements ?? [], {
      directPartPath: slide.partPath, ...optionalField('layoutPartPath', layout?.partPath), ...optionalField('masterPartPath', master?.partPath),
    }),
    inheritedElements: inheritedPptxSlideElements(layout, master, slide.showMasterShapes),
    inheritedBackground,
    inheritedBackgroundOrigin,
    directBackground,
    background: directBackground ?? inheritedBackground,
    backgroundOrigin: directBackground ? 'slide' : inheritedBackgroundOrigin,
  } as const));
  return { nextSlide, text, resources };
}

function projectSlidePaint(shapes: readonly PresentationDrawing[], slideId: string, dirtyFields: PresentationSnapshot['dirtyFields'], theme: PresentationTheme | undefined) {
  return Object.freeze(shapes.map(shape => {
    const fields = dirtyFields[`pptx:shape:${slideId}:${shape.id}`] ?? [];
    const next = { ...shape };
    function update<K extends 'fill' | 'line' | 'effects' | 'appearance3d' | 'chartAppearance'>(key: K) {
      if (!fields.includes(key) && shape[key]) next[key] = projectPptxSchemeColors(shape[key], theme);
    }
    for (const key of ['fill', 'line', 'effects', 'appearance3d', 'chartAppearance'] as const) update(key);
    if (shape.children) next.children = projectSlidePaint(shape.children, slideId, dirtyFields, theme);
    return Object.freeze(next);
  }));
}

export function refreshPptxLayoutText(ast: PresentationSnapshot, slide: PresentationSlide, native: import('../presentation/presentationModel.js').SlideTextSource | undefined, elements: readonly PresentationDrawing[], layout: DesignPart | undefined, master: DesignPart | undefined, projectText: ReturnType<typeof projectPptxLayoutMarkup>['text']) {
  if (!native) return { elements, dirtyFields: ast.dirtyFields };
  const boxes = { ...native.boxes };
  const dirtyFields = { ...ast.dirtyFields };
  const visit = (shapes: readonly PresentationDrawing[]) : readonly PresentationDrawing[] => Object.freeze(shapes.map(shape => {
    const childState = shape.children ? { children: visit(shape.children) } : {};
    const box = boxes[shape.id];
    if (!box?.syntax) return Object.keys(childState).length ? Object.freeze({ ...shape, ...childState }) : shape;
    const inheritance = pptxSlideTextInheritance(shape.placeholder, layout, master, ast.textInheritance);
    const textBody = projectText(box.syntax, inheritance.styles);
    boxes[shape.id] = Object.freeze({
      ...box, inheritedListStyles: inheritance.styles, inheritedBoxProperties: inheritance.properties,
    });
    const nodeId = `pptx:shape:${slide.id}:${shape.id}`;
    const fields = dirtyFields[nodeId] ?? [];
    if (fields.includes('textBody') || fields.includes('textCharacters')) {
      dirtyFields[nodeId] = Object.freeze([...fields.filter((field) => !['textBody', 'textCharacters'].includes(field)), 'nativeTextBody']);
    }
    return Object.freeze({ ...shape, ...childState, text: textBody.text, textBody });
  }));
  return { elements: visit(elements), native: Object.freeze({ ...native, boxes: Object.freeze(boxes) }), dirtyFields };
}

function modified(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'clean' ? createNodeMeta({ ...meta, dirtyState: 'modified' }) : meta;
}
