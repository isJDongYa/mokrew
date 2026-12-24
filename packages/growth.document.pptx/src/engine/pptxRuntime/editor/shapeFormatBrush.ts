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
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { capturePptxShapeFormat } from '../ast/shapeFormatPainter.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { decodePptxShapeClipboard } from '../parser/shapeClipboard.js';
import { projectPptxDrawingFormat } from '../presentation/drawingModel.js';
import { firstChild } from '../presentation/editorXmlSupport.js';
import { prepareClipboardGraph } from './clipboardPaste.js';
import { copyNamespaces, directShapes, remapRelationshipAttributes } from './shapeClipboard.js';

const replacements = new Set(['resetFill', 'resetLine', 'resetTheme', 'fill', 'line', 'effects', 'pictureFill', 'drawing3dMarkup']);
const brushTargets = new Set(['shape', 'connector', 'group', 'image', 'video', 'audio']);

export function paintPptxAstShapeFormat(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries, drawingFragment?: import('../parser/shapeClipboard.js').DrawingFragment) {
  const slide = ast.presentation.slides.find((item: PresentationSlide) => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const target = findDrawing(slide.elements, command.shapeId);
  if (!target) throw new Error('PPTX shape was not found: ' + command.shapeId);
  if (!brushTargets.has(target.type)) throw new Error('PPTX format painting requires drawing objects with native shape properties');
  const data = decodePptxShapeClipboard(command.dataBase64, drawingFragment);
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const { source, manifest } = data;
  if (manifest.conformance !== ast.source.conformance || source.name.namespaceUri !== profile.presentationml) {
    throw new Error('PPTX object copy requires matching Strict or Transitional packages');
  }
  const common = firstChild(source, 'cSld'), tree = firstChild(common, 'spTree');
  const [from, ...others] = directShapes(tree, profile.presentationml);
  if (!tree || !common || !from || others.length) throw new Error('PPTX painting requires exactly one source object');
  copyNamespaces(from, [tree, common, source]);
  const group = target.type === 'group';
  const picture = !group && target.type !== 'shape';
  const format = capturePptxShapeFormat(from, profile, group, copyNamespaces);
  const markup = [...format.properties, ...(format.style ? [format.style] : [])];
  const graph = prepareClipboardGraph(ast, slide, command, sourceEntries, data, markup, profile, target.id);
  for (const node of markup) {
    remapRelationshipAttributes(node, profile.relationshipAttributes, graph.relationIds);
    freezePptxTextMarkup(node);
  }
  const syntax = Object.freeze({ properties: Object.freeze(format.properties), ...optionalField('style', format.style) });
  const resources = new Set(ast.resourcePaths);
  const mimeTypes = { ...ast.resourceMimeTypes };
  const node = ooxmlElement(ooxmlName('p', group ? 'grpSpPr' : 'spPr', profile.presentationml), [], [...syntax.properties]);
  const destination = graph.destinationModel;
  const projection = projectPptxDrawingFormat(node, syntax.style, {
    theme: slide.theme, relationshipMap: new Map(graph.relationships.map(item => [item.id, item])),
    entries: new Map([...sourceEntries, ...graph.entries]),
    packageModel: {
      contentTypes: { defaults: { ...destination.contentTypes.defaults, ...graph.model.contentTypes.defaults },
        overrides: { ...destination.contentTypes.overrides, ...graph.model.contentTypes.overrides },
        overrideKeys: graph.model.contentTypes.overrideKeys },
      relationshipSets: [...destination.relationshipSets, ...graph.model.relationshipSets],
    },
    addResource(partPath: string, mime?: string) {
      resources.add(partPath);
      if (mime) mimeTypes[partPath] = mime;
      return partPath;
    },
  }, { group, picture });
  const template = templateAppearance(ast, target.placeholderSources);
  const effective = Object.freeze(omitUndefined({ ...projection, fill: projection.fill ?? template.fill, line: projection.line ?? template.line,
    effects: projection.effects?.length ? projection.effects : template.effects ?? projection.effects }));
  const frame = 'pptx:slide:' + slide.id;
  const nodeId = 'pptx:shape:' + slide.id + ':' + target.id;
  const rootMeta = modified(ast.meta);
  const nextSlide = Object.freeze({
    ...slide, meta: modified(slide.meta),
    elements: replaceDrawing(slide.elements, target.id, effective, true),
    directElements: slide.directElements && replaceDrawing(slide.directElements, target.id, projection),
  });
  const fields = Object.freeze((ast.dirtyFields[nodeId] ?? []).filter((field) => !replacements.has(field)));
  const nativeEdit = Object.freeze({
    kind: 'paintClipboardFormat', slideId: slide.id, shapeId: target.id, format: syntax,
    parts: Object.freeze(graph.parts), relationships: Object.freeze(graph.relationships),
  });
  const assets = Object.fromEntries(graph.parts.map(part => [part.partPath, Object.freeze({ dataBase64: part.dataBase64 })]));
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta,
        slides: Object.freeze(ast.presentation.slides.map((item: PresentationSlide) => item === slide ? nextSlide : item)) }),
      dirtyFields: Object.freeze({ ...ast.dirtyFields, [nodeId]: fields }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, frame, nodeId])]),
      drawingEffectEdits: Object.freeze((ast.drawingEffectEdits ?? []).filter((edit: Record<string, unknown>) =>
        edit.slideId !== slide.id || edit.shapeId !== target.id)),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, nativeEdit]),
      clipboardAssets: Object.freeze({ ...ast.clipboardAssets, ...assets }),
      resourcePaths: Object.freeze([...resources].sort()),
      resourceMimeTypes: Object.freeze(mimeTypes),
    }),
    changed: true, changedNodeIds: Object.freeze([frame, nodeId]), reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property: 'format' })]),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

function findDrawing(elements: readonly PresentationDrawing[], id: string | undefined): PresentationDrawing | undefined {
  for (const item of elements ?? []) {
    if (item.id === id) return item;
    const child = item.children && findDrawing(item.children, id);
    if (child) return child;
  }
  return undefined;
}

function replaceDrawing(elements: readonly PresentationDrawing[], id: string, appearance: Pick<PresentationDrawing, 'fill' | 'line' | 'effects' | 'styleInheritance' | 'appearance3d' | 'drawing3dMarkup' | 'canEditShapeEffects'>, metadata = false): readonly PresentationDrawing[] {
  let changed = false;
  const next = elements.map(item => {
    if (item.id === id) {
      changed = true;
      return Object.freeze(omitUndefined({ ...item, ...appearance, fill: appearance.fill, line: appearance.line,
        styleInheritance: appearance.styleInheritance, appearance3d: appearance.appearance3d, drawing3dMarkup: appearance.drawing3dMarkup,
        ...(metadata && item.meta ? { meta: modified(item.meta) } : {}) }));
    }
    const children = item.children && replaceDrawing(item.children, id, appearance, metadata);
    if (children === item.children) return item;
    changed = true;
    return Object.freeze({ ...item, ...optionalField('children', children) });
  });
  return changed ? Object.freeze(next) : elements;
}

export function templateAppearance(ast: PresentationSnapshot, sources: PresentationDrawing['placeholderSources']) {
  const shape = (parts: readonly {partPath: string; elements: readonly PresentationDrawing[]}[], reference?: { partPath: string; shapeId: string }) => reference && findDrawing(parts.find(part => part.partPath === reference.partPath)?.elements ?? [],
    reference.shapeId);
  const layout = shape(ast.presentation.layouts, sources?.layout);
  const master = shape(ast.presentation.masters, sources?.master);
  return { fill: layout?.fill ?? master?.fill, line: layout?.line ?? master?.line,
    effects: layout?.effects?.length ? layout.effects : master?.effects };
}

function modified(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}
