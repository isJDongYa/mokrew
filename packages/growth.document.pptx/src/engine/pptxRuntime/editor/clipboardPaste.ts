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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import type {
  PresentationDrawing, PresentationEdit, PresentationNamespaces, PresentationSlide,
  PresentationSnapshot,
} from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { posix as path } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { readPptxDrawingId, writePptxDrawingId } from '../presentation/drawingCreationId.js';
import { newPptxDrawingId, allocatePptxNativeId, PPTX_MAX_SHAPE_ID, pptxNativeId } from '../ast/nodeIdentity.js';
import { captureSelectedTiming, mergeSelectedTiming, replacePaintedTiming } from '../ast/shapeClipboardTiming.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { capturePptxTiming } from '../ast/timingModel.js';
import { decodePptxShapeClipboard, parsePptxClipboardDrawings, pptxShapeClipboardManifestPath } from '../parser/shapeClipboard.js';
import { allDescendants, attribute, firstChild, relativeTarget, relationshipPart } from '../presentation/editorXmlSupport.js';
import { pptxRelationshipsFor } from '../presentation/package.js';
import { copyNamespaces, directShapes, identityNodes, partTypes, partsComparisonKey,
  pruneShapeLinks, relationTarget, remapRelationshipAttributes, trackParts, usedRelationships } from './shapeClipboard.js';

export function pastePptxAstShapes(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries, drawingFragment?: import('../parser/shapeClipboard.js').DrawingFragment) {
  const slideIndex = ast.presentation.slides.findIndex((item: PresentationSlide) => item.id === command.slideId);
  if (slideIndex < 0) throw new Error('PPTX slide was not found: ' + command.slideId);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const data = decodePptxShapeClipboard(command.dataBase64, drawingFragment);
  const { source, manifest } = data;
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  if (manifest.conformance !== ast.source.conformance || source.name.namespaceUri !== profile.presentationml) {
    throw new Error('PPTX object copy requires matching Strict or Transitional packages');
  }
  const sourceCommon = firstChild(source, 'cSld');
  const sourceTree = firstChild(sourceCommon, 'spTree');
  const drawings = directShapes(sourceTree, profile.presentationml);
  if (!sourceTree || !sourceCommon || !drawings.length || drawings.length > 500) throw new Error('PPTX clipboard drawing is empty or invalid');
  for (const shape of drawings) copyNamespaces(shape, [sourceTree, sourceCommon, source]);
  const ids = new Map<string, string>();
  const parents: Record<string, string> = {};
  const used = new Set(['1', ...(ast.authoredShapeIdsBySlide?.[slide.id] ?? []), ...(ast.retiredIdentities.shapes[slide.id] ?? [])]);
  for (const shape of flattenDrawings(slide.elements)) used.add(shape.id);
  for (const shape of drawings) for (const identity of identityNodes(shape)) {
    const previous = attribute(identity, 'id');
    if (!previous || !pptxNativeId(previous, 1, PPTX_MAX_SHAPE_ID) || ids.has(previous)) {
      throw new Error('PPTX clipboard drawing identities must be unique integers');
    }
    const id = allocatePptxNativeId(used, 1, PPTX_MAX_SHAPE_ID);
    ids.set(previous, id);
    if (readPptxDrawingId(identity, profile.drawingml)) writePptxDrawingId(identity, profile.drawingml, newPptxDrawingId());
    used.add(id);
    setOoxmlAttribute(identity, ooxmlName('', 'id', ''), id);
  }
  const rootId = ids.values().next().value;
  if (!rootId) throw new Error('PPTX clipboard contains no native drawing identities');
  const timing = firstChild(source, 'timing');
  const nodes = timing ? [...drawings, timing] : drawings;
  const graph = prepareClipboardGraph(ast, slide, command, sourceEntries, data, nodes, profile, rootId);
  for (const drawing of drawings) {
    pruneShapeLinks(drawing, ids);
    remapRelationshipAttributes(drawing, profile.relationshipAttributes, graph.relationIds);
  }
  for (const drawing of drawings) freezePptxTextMarkup(drawing);
  const { shapes, boxes, resources } = parsePptxClipboardDrawings(drawings, {
    ...graph, theme: slide.theme, presentationml: profile.presentationml,
  });
  const annotate = (item: PresentationDrawing) : PresentationDrawing => Object.freeze({ ...item,
    ...(item.children ? { children: Object.freeze(item.children.map(annotate)) } : {}),
    meta: createNodeMeta({ nodeId: 'pptx:shape:' + slide.id + ':' + item.id, dirtyState: 'created' }),
  });
  const elements = Object.freeze(shapes.map(annotate));
  const resourcePaths = Object.freeze([...new Set([...ast.resourcePaths, ...resources.keys()])].sort());
  const resourceMimeTypes = Object.freeze({ ...ast.resourceMimeTypes,
    ...Object.fromEntries([...resources].flatMap(([part, mime]) => mime ? [[part, mime] as const] : [])) });
  const timeline = timing && pasteTiming(slide, timing, source, ids, graph.relationIds, profile);
  const rootMeta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const slideKey = 'pptx:slide:' + slide.id;
  const groups = new Map(flattenDrawings(slide.elements).filter((item) => item.type === 'group').map((item) => [item.id, item]));
  const additions = new Map<string | undefined, PresentationDrawing[]>();
  const structuralChanges = Object.freeze(elements.map(shape => {
    const parentId = parents[shape.id];
    const parent = parentId ? groups.get(parentId) : undefined;
    if (parentId && !parent) throw new Error('PPTX destination group was not found');
    const siblings = additions.get(parentId) ?? [];
    const position = (parent ? parent.children?.length ?? 0 : slide.elements.length) + siblings.length;
    siblings.push(shape);
    additions.set(parentId, siblings);
    return Object.freeze({ kind: 'insert', nodeId: shape.meta?.nodeId ?? 'pptx:shape:' + slide.id + ':' + shape.id,
      parentNodeId: parentId ? 'pptx:shape:' + slide.id + ':' + parentId : slideKey, position });
  }));
  const hasGroupedCopies = additions.size > (additions.has(undefined) ? 1 : 0);
  const append = (values: readonly PresentationDrawing[], parentId?: string) : readonly PresentationDrawing[] => {
    const siblings = additions.get(parentId);
    const nested = hasGroupedCopies
      ? values.map(item => {
        if (!item.children) return item;
        const children = append(item.children, item.id);
        return children === item.children ? item : Object.freeze({ ...item, children });
      }) : values;
    if (siblings) return Object.freeze([...nested, ...siblings]);
    return nested.some((item, index) => item !== values[index]) ? Object.freeze(nested) : values;
  };
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({ ...slide, ...timeline,
    elements: append(slide.elements), directElements: append(slide.directElements ?? slide.elements),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }),
  });
  const affected = Object.freeze([slideKey, ...flattenDrawings(elements).flatMap((item) => item.meta ? [item.meta.nodeId] : [])]);
  const text = ast.textBodiesBySlide[slide.id];
  const dirtyFields = { ...ast.dirtyFields };
  if (timeline) dirtyFields[slideKey] = Object.freeze([...new Set([...(dirtyFields[slideKey] ?? []), 'animations'])]);
  const authoredGroups = Object.fromEntries(drawings.flatMap(shape => [shape, ...allDescendants(shape)]).filter(shape =>
    shape.name.namespaceUri === profile.presentationml && shape.name.localName === 'grpSp').map(group => {
    const identity = firstChild(firstChild(group, 'nvGrpSpPr'), 'cNvPr');
    const id = attribute(identity, 'id');
    if (!id) throw new Error('PPTX group identity is missing');
    return [id, Object.freeze(identityNodes(group).flatMap(node => attribute(node, 'id') ?? []))] as const;
  }));
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      resourcePaths, resourceMimeTypes,
      ...stageClipboardInsertion(ast, slide.id, graph, drawings, parents),
      textBodiesBySlide: Object.freeze({ ...ast.textBodiesBySlide,
        [slide.id]: Object.freeze({ ...text, sourcePart: text?.sourcePart ?? slide.partPath, boxes: Object.freeze({ ...text?.boxes, ...boxes }) }),
      }),
      authoredGroupShapeIdsBySlide: Object.freeze({ ...ast.authoredGroupShapeIdsBySlide,
        [slide.id]: Object.freeze({ ...ast.authoredGroupShapeIdsBySlide?.[slide.id], ...authoredGroups }),
      }),
      dirtyFields: Object.freeze(dirtyFields),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...affected])]),
    }),
    changed: true, changedNodeIds: affected, structuralChanges, reportChangedParts: true,
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

export function paintPptxAstShapeAnimation(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries, drawingFragment?: import('../parser/shapeClipboard.js').DrawingFragment) {
  const slide = ast.presentation.slides.find((item: PresentationSlide) => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const target = flattenDrawings(slide.elements).find((shape) => shape.id === command.shapeId);
  if (!target) throw new Error('PPTX shape was not found: ' + command.shapeId);
  const data = decodePptxShapeClipboard(command.dataBase64, drawingFragment);
  const { source, manifest } = data;
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  if (manifest.conformance !== ast.source.conformance || source.name.namespaceUri !== profile.presentationml) {
    throw new Error('PPTX object copy requires matching Strict or Transitional packages');
  }
  const sourceTree = firstChild(firstChild(source, 'cSld'), 'spTree');
  const shapes = directShapes(sourceTree, profile.presentationml);
  const sourceId = shapes.length === 1 && attribute(identityNodes(shapes[0])[0], 'id');
  if (!sourceId) throw new Error('PPTX painting requires exactly one source object');
  const timing = firstChild(source, 'timing');
  if (!timing) throw new Error('PPTX source object has no transferable animation');
  const graph = prepareClipboardGraph(ast, slide, command, sourceEntries, data, [timing], profile, target.id);
  const timeline = pasteTiming(slide, timing, source, new Map([[sourceId, target.id]]), graph.relationIds, profile, target.id);
  const rootMeta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const slideKey = 'pptx:slide:' + slide.id;
  const targetKey = 'pptx:shape:' + slide.id + ':' + target.id;
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta,
        slides: Object.freeze(ast.presentation.slides.map((item: PresentationSlide) => item === slide
          ? Object.freeze({ ...slide, ...timeline, meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }) }) : item)),
      }),
      ...stageClipboardInsertion(ast, slide.id, graph, []),
      dirtyFields: Object.freeze({ ...ast.dirtyFields,
        [slideKey]: Object.freeze([...new Set([...(ast.dirtyFields[slideKey] ?? []), 'animations'])]),
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, slideKey])]),
    }),
    changed: true, changedNodeIds: Object.freeze([slideKey, targetKey]), reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId: targetKey, property: 'animations' })]),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

function stageClipboardInsertion(ast: PresentationSnapshot, slideId: string, graph: ReturnType<typeof prepareClipboardGraph>, drawings: OoxmlXmlElement[], parents?: Record<string, string>) {
  if (!drawings.length && !graph.parts.length && !graph.relationships.length) return {};
  const assets = Object.fromEntries(graph.parts.map(({ partPath, dataBase64 }) => [partPath, Object.freeze({ dataBase64 })]));
  const insertion = Object.freeze({
    kind: 'insertClipboardShapes', slideId, drawings: Object.freeze(drawings),
    parts: Object.freeze(graph.parts), relationships: Object.freeze(graph.relationships),
    ...(parents && Object.keys(parents).length ? { parents: Object.freeze(parents) } : {}),
  });
  return { clipboardAssets: Object.freeze({ ...ast.clipboardAssets, ...assets }),
    shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, insertion]) };
}

export function prepareClipboardGraph(ast: PresentationSnapshot, slide: PresentationSlide, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries, data: ReturnType<typeof decodePptxShapeClipboard>, nodes: OoxmlXmlElement[], profile: Pick<PresentationNamespaces, 'relationshipAttributes'>, rootId: string) {
  const { fragment, manifest, sourceModel } = data;
  const usedParts = new Set([...sourceEntries.keys(), ...Object.keys(ast.clipboardAssets ?? {}),
    ...ast.presentation.slides.map((item: PresentationSlide) => item.partPath)].map(partsComparisonKey));
  const assigned = new Map<string, string>();
  // Only stage asset bytes and semantic relationships. The compiler owns the
  // destination content type manifest and every generated .rels part.
  const graphEntries = new Map<string, Uint8Array>();
  const overrides: Record<string, string> = {};
  let nextPart = 0;
  const assign = (part: string) => {
    if (part === manifest.slidePart || part === pptxShapeClipboardManifestPath) {
      throw new Error('PPTX clipboard relationship points to fragment metadata');
    }
    const extension = path.extname(part);
    const stem = path.join(path.dirname(part), path.basename(part, extension)) + '-paste';
    let target: string;
    do { target = stem + (++nextPart) + extension; }
    while (usedParts.has(partsComparisonKey(target)) || usedParts.has(partsComparisonKey(relationshipPart(target))));
    usedParts.add(partsComparisonKey(target));
    usedParts.add(partsComparisonKey(relationshipPart(target)));
    assigned.set(part, target);
    const bytes = fragment.get(part);
    const mimeType = partTypes(sourceModel, part);
    if (!bytes || !mimeType) throw new Error('Missing PPTX clipboard part: ' + part);
    graphEntries.set(target, bytes);
    overrides[target] = mimeType;
  };
  const selected = usedRelationships(nodes, profile.relationshipAttributes);
  const incoming = pptxRelationshipsFor(sourceModel, manifest.slidePart).filter(relation => selected.has(relation.id));
  const isSlide = (relation: import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship) => relation.targetMode === 'Internal' && relation.type === profile.relationshipAttributes + '/slide';
  const copied = trackParts(fragment, sourceModel,
    incoming.filter(relation => relation.targetMode === 'Internal' && !isSlide(relation)).map(relationTarget), assign);
  const dependency = (relation: import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship, owner: string) => {
    if (relation.targetMode === 'External') return relation;
    const source = relationTarget(relation);
    const target = assigned.get(source);
    if (!target) throw new Error('PPTX clipboard resource graph is incomplete');
    const suffix = relation.resolvedTarget.slice(source.length);
    return { ...relation, target: relativeTarget(owner, target) + suffix, resolvedTarget: target + suffix };
  };
  const parts = [...copied].map(part => {
    const partPath = assigned.get(part);
    if (!partPath || !overrides[partPath]) throw new Error('PPTX clipboard part was not allocated: ' + part);
    const bytes = graphEntries.get(partPath);
    if (!bytes) throw new Error('Missing PPTX clipboard part: ' + part);
    const relationships = Object.freeze(pptxRelationshipsFor(sourceModel, part).map(item => Object.freeze(dependency(item, partPath))));
    return Object.freeze({ partPath, mimeType: overrides[partPath], dataBase64: Buffer.from(bytes).toString('base64'),
      relationships });
  });
  const packageModel = ast.source;
  const usedIds = new Set(pptxRelationshipsFor(packageModel, slide.partPath).map(item => item.id));
  for (const relation of ast.importedRelationships?.[slide.partPath] ?? []) usedIds.add(relation.id);
  for (const edit of ast.shapeStructureEdits) if (edit.slideId === slide.id) {
    for (const relation of edit.relationships ?? []) usedIds.add(relation.id);
    for (const relation of edit.pictures?.relationships ?? []) usedIds.add(relation.id);
  }
  const relationIds = new Map<string, string>();
  const relationships: Readonly<{ id: string; type: string; target: string; targetMode: 'Internal' | 'External';
    resolvedTarget: string; diagnostic?: string }>[] = [];
  let nextId = 0;
  for (const relation of incoming) {
    let mapped: OoxmlPackageRelationship;
    if (isSlide(relation)) {
      const previous = relationTarget(relation);
      const target = previous === manifest.slidePart ? slide.partPath : previous;
      if (target !== slide.partPath && (!command.sameDocument || !ast.presentation.slides.some((item: PresentationSlide) => item.partPath === target))) continue;
      mapped = { ...relation, target: relativeTarget(slide.partPath, target) + relation.resolvedTarget.slice(previous.length),
        resolvedTarget: target + relation.resolvedTarget.slice(previous.length) };
    } else mapped = dependency(relation, slide.partPath);
    let id: string;
    do { id = 'rIdMokrewPaste' + rootId + '_' + (++nextId); } while (usedIds.has(id));
    usedIds.add(id);
    relationIds.set(relation.id, id);
    relationships.push(Object.freeze({ ...mapped, id }));
  }
  const model = {
    contentTypes: { defaults: {}, overrides: Object.fromEntries(parts.map(part => ['/' + part.partPath, part.mimeType])),
      overrideKeys: new Map(parts.map(part => [partsComparisonKey(part.partPath), part.mimeType])) },
    relationshipSets: parts.filter(part => part.relationships.length).map(part => ({
      sourcePart: part.partPath, relationshipPart: relationshipPart(part.partPath), relationships: part.relationships,
    })),
  };
  for (const relation of relationships) {
    if (isSlide(relation) && !graphEntries.has(relation.resolvedTarget)) {
      // A slide staged in the destination still resolves as a current native action target.
      graphEntries.set(relation.resolvedTarget, sourceEntries.get(relation.resolvedTarget) ?? new Uint8Array());
    }
  }
  return { parts, relationships, relationIds, entries: graphEntries, model, destinationModel: packageModel };
}

function pasteTiming(slide: PresentationSlide, timing: OoxmlXmlElement, source: OoxmlXmlElement, ids: Map<string, string>, relationships: ReadonlyMap<string, string>, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, brushTarget?: string) {
  copyNamespaces(timing, [source]);
  remapRelationshipAttributes(timing, profile.relationshipAttributes, relationships);
  return mergeDrawingTiming(slide, timing, ids, profile, brushTarget);
}

// Same-page copies keep the page's existing sound and media relationships.
// Capture once for the whole selection so that click triggers can cross roots.
export function duplicatePptxDrawingTiming(slide: PresentationSlide, ids: ReadonlyMap<string, string>, conformance: PresentationSnapshot['source']['conformance']) {
  const timing = captureSelectedTiming(slide.timing, ids);
  if (timing) return mergeDrawingTiming(slide, timing, ids, pptxDrawingMarkupProfile(conformance));
  return undefined;
}

function mergeDrawingTiming(slide: PresentationSlide, timing: OoxmlXmlElement, ids: ReadonlyMap<string, string>, profile: Pick<PresentationNamespaces, 'presentationml'>, brushTarget?: string) {
  const frame = ooxmlElement(ooxmlName(slide.timingPrefix ?? 'p', 'sld', profile.presentationml),
    [...slide.timingAttributes ?? []], slide.timing ? [cloneOoxmlNode(slide.timing)] : []);
  const positions = brushTarget && replacePaintedTiming(frame, brushTarget);
  mergeSelectedTiming(timing, frame, ids, copyNamespaces, positions || undefined);
  const [effective] = processMarkupCompatibility({ kind: 'document', children: [frame] }, SUPPORTED_PPTX_NAMESPACES).children;
  return capturePptxTiming(firstChild(frame, 'timing'), firstChild(effective?.kind === 'element' ? effective : undefined, 'timing'));
}

function flattenDrawings(elements: readonly PresentationDrawing[]): readonly PresentationDrawing[] {
  return elements.flatMap(item => [item, ...(item.embeddedObject?.fallback ? [item.embeddedObject.fallback] : []),
    ...flattenDrawings(item.children ?? [])]);
}
