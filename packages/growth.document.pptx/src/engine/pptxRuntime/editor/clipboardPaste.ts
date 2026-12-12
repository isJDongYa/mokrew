// @ts-nocheck
import { posix as path } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { allocatePptxNativeId, PPTX_MAX_SHAPE_ID, pptxNativeId } from '../ast/nodeIdentity.js';
import { mergeSelectedTiming, replacePaintedTiming } from '../ast/shapeClipboardTiming.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { capturePptxTiming } from '../ast/timingModel.js';
import { decodePptxShapeClipboard, parsePptxClipboardDrawings, pptxShapeClipboardManifestPath } from '../parser/shapeClipboard.js';
import { allDescendants, attribute, ensureChild, ensureTransform, firstChild, relativeTarget, relationshipPart, validateBounds } from '../presentation/editorXmlSupport.js';
import { pptxRelationshipsFor } from '../presentation/package.js';
import { capturePptxShapes, copyNamespaces, directShapes, identityNodes, partTypes, partsComparisonKey,
  pruneShapeLinks, relationTarget, remapRelationshipAttributes, trackParts, usedRelationships } from './shapeClipboard.js';
import { isStraightDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { pptxShapeCopyPlacements } from './nudgeShapes.js';

const contentTypesSeed = Buffer.from('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');

export function duplicatePptxAstShapes(ast, command, sourceEntries, materialized) {
  const placements = pptxShapeCopyPlacements(ast, command);
  if (!placements.length) return undefined;
  const { slideId } = command;
  const { dataBase64 } = capturePptxShapes(materialized, ast, { slideId, shapeIds: placements.map(item => item.shapeId) }, true);
  return pastePptxAstShapes(ast, { slideId, sameDocument: true, dataBase64 }, sourceEntries,
    new Map(placements.map(item => [item.shapeId, item])));
}

export function pastePptxAstShapes(ast, command, sourceEntries, placements) {
  const slideIndex = ast.presentation.slides.findIndex(item => item.id === command.slideId);
  if (slideIndex < 0) throw new Error('PPTX slide was not found: ' + command.slideId);
  const slide = ast.presentation.slides[slideIndex];
  const data = decodePptxShapeClipboard(command.dataBase64);
  const { source, manifest } = data;
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  if (manifest.conformance !== ast.source.conformance || source.name.namespaceUri !== profile.presentationml) {
    throw new Error('PPTX object copy requires matching Strict or Transitional packages');
  }
  const sourceCommon = firstChild(source, 'cSld');
  const sourceTree = firstChild(sourceCommon, 'spTree');
  const drawings = directShapes(sourceTree, profile.presentationml);
  if (!drawings.length || drawings.length > 500) throw new Error('PPTX clipboard drawing is empty or invalid');
  for (const shape of drawings) copyNamespaces(shape, [sourceTree, sourceCommon, source]);
  const ids = new Map();
  const parents = {};
  const used = new Set(['1', ...(ast.authoredShapeIdsBySlide?.[slide.id] ?? []), ...(ast.retiredIdentities.shapes[slide.id] ?? [])]);
  for (const shape of flattenDrawings(slide.elements)) used.add(shape.id);
  for (const shape of drawings) for (const [index, identity] of identityNodes(shape).entries()) {
    const previous = attribute(identity, 'id');
    if (!pptxNativeId(previous, 1, PPTX_MAX_SHAPE_ID) || ids.has(previous)) {
      throw new Error('PPTX clipboard drawing identities must be unique integers');
    }
    const id = allocatePptxNativeId(used, 1, PPTX_MAX_SHAPE_ID);
    ids.set(previous, id);
    used.add(id);
    setOoxmlAttribute(identity, ooxmlName('', 'id', ''), id);
    if (index === 0 && placements) {
      const placement = placements.get(previous);
      if (!placement) throw new Error('PPTX drawing copy placement was not found');
      if (placement.parentId) parents[id] = placement.parentId;
      const preset = attribute(firstChild(firstChild(shape, 'spPr'), 'prstGeom'), 'prst');
      const bounds = validateBounds(placement.bounds, shape.name.localName === 'cxnSp' || isStraightDrawingLinePreset(preset));
      const transform = ensureTransform(shape, profile);
      const offset = ensureChild(transform, 'off', transform.name.prefix, transform.name.namespaceUri);
      setOoxmlAttribute(offset, ooxmlName('', 'x', ''), String(bounds.x));
      setOoxmlAttribute(offset, ooxmlName('', 'y', ''), String(bounds.y));
    }
  }
  if (!ids.size) throw new Error('PPTX clipboard contains no native drawing identities');
  const timing = firstChild(source, 'timing');
  const nodes = timing ? [...drawings, timing] : drawings;
  const graph = prepareClipboardGraph(ast, slide, command, sourceEntries, data, nodes, profile, ids.values().next().value);
  for (const drawing of drawings) {
    pruneShapeLinks(drawing, ids);
    remapRelationshipAttributes(drawing, profile.relationshipAttributes, graph.relationIds);
  }
  for (const drawing of drawings) freezePptxTextMarkup(drawing);
  const { shapes, boxes, resources } = parsePptxClipboardDrawings(drawings, {
    ...graph, theme: slide.theme, presentationml: profile.presentationml,
  });
  const annotate = item => Object.freeze({ ...item,
    ...(item.children ? { children: Object.freeze(item.children.map(annotate)) } : {}),
    meta: createNodeMeta({ nodeId: 'pptx:shape:' + slide.id + ':' + item.id, dirtyState: 'created' }),
  });
  const elements = Object.freeze(shapes.map(annotate));
  const resourcePaths = Object.freeze([...new Set([...ast.resourcePaths, ...resources.keys()])].sort());
  const resourceMimeTypes = Object.freeze({ ...ast.resourceMimeTypes,
    ...Object.fromEntries([...resources].filter(([, mime]) => mime)) });
  const timeline = timing && pasteTiming(slide, timing, source, ids, graph.relationIds, profile);
  const rootMeta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const slideKey = 'pptx:slide:' + slide.id;
  const groups = new Map(flattenDrawings(slide.elements).filter(item => item.type === 'group').map(item => [item.id, item]));
  const additions = new Map();
  const structuralChanges = Object.freeze(elements.map(shape => {
    const parentId = parents[shape.id];
    const parent = parentId ? groups.get(parentId) : undefined;
    if (parentId && !parent) throw new Error('PPTX destination group was not found');
    const siblings = additions.get(parentId) ?? [];
    const position = (parent ? parent.children.length : slide.elements.length) + siblings.length;
    siblings.push(shape);
    additions.set(parentId, siblings);
    return Object.freeze({ kind: 'insert', nodeId: shape.meta.nodeId,
      parentNodeId: parentId ? 'pptx:shape:' + slide.id + ':' + parentId : slideKey, position });
  }));
  const hasGroupedCopies = additions.size > (additions.has(undefined) ? 1 : 0);
  const append = (values, parentId) => {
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
  const affected = Object.freeze([slideKey, ...flattenDrawings(elements).flatMap(item => item.meta ? [item.meta.nodeId] : [])]);
  const text = ast.textBodiesBySlide[slide.id];
  const dirtyFields = { ...ast.dirtyFields };
  if (timeline) dirtyFields[slideKey] = Object.freeze([...new Set([...(dirtyFields[slideKey] ?? []), 'animations'])]);
  const authoredGroups = Object.fromEntries(drawings.flatMap(shape => [shape, ...allDescendants(shape)]).filter(shape =>
    shape.name.namespaceUri === profile.presentationml && shape.name.localName === 'grpSp').map(group => {
    const identity = firstChild(firstChild(group, 'nvGrpSpPr'), 'cNvPr');
    return [attribute(identity, 'id'), Object.freeze(identityNodes(group).map(node => attribute(node, 'id')))];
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

export function paintPptxAstShapeAnimation(ast, command, sourceEntries) {
  const slide = ast.presentation.slides.find(item => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const target = flattenDrawings(slide.elements).find(shape => shape.id === command.shapeId);
  if (!target) throw new Error('PPTX shape was not found: ' + command.shapeId);
  const data = decodePptxShapeClipboard(command.dataBase64);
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
        slides: Object.freeze(ast.presentation.slides.map(item => item === slide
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

function stageClipboardInsertion(ast, slideId, graph, drawings, parents) {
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

export function prepareClipboardGraph(ast, slide, command, sourceEntries, data, nodes, profile, rootId) {
  const { fragment, manifest, sourceModel } = data;
  const usedParts = new Set([...sourceEntries.keys(), ...Object.keys(ast.clipboardAssets ?? {}),
    ...ast.presentation.slides.map(item => item.partPath)].map(partsComparisonKey));
  const assigned = new Map();
  const graphEntries = new Map([['[Content_Types].xml', contentTypesSeed]]);
  const overrides = {};
  let nextPart = 0;
  const assign = part => {
    if (part === manifest.slidePart || part === pptxShapeClipboardManifestPath) {
      throw new Error('PPTX clipboard relationship points to fragment metadata');
    }
    const extension = path.extname(part);
    const stem = path.join(path.dirname(part), path.basename(part, extension)) + '-paste';
    let target;
    do { target = stem + (++nextPart) + extension; }
    while (usedParts.has(partsComparisonKey(target)) || usedParts.has(partsComparisonKey(relationshipPart(target))));
    usedParts.add(partsComparisonKey(target));
    usedParts.add(partsComparisonKey(relationshipPart(target)));
    assigned.set(part, target);
    graphEntries.set(target, fragment.get(part));
    overrides[target] = partTypes(sourceModel, part);
  };
  const selected = usedRelationships(nodes, profile.relationshipAttributes);
  const incoming = pptxRelationshipsFor(sourceModel, manifest.slidePart).filter(relation => selected.has(relation.id));
  const isSlide = relation => relation.targetMode === 'Internal' && relation.type === profile.relationshipAttributes + '/slide';
  const copied = trackParts(fragment, sourceModel,
    incoming.filter(relation => relation.targetMode === 'Internal' && !isSlide(relation)).map(relationTarget), assign);
  const dependency = (relation, owner) => {
    if (relation.targetMode === 'External') return relation;
    const source = relationTarget(relation);
    const target = assigned.get(source);
    if (!target) throw new Error('PPTX clipboard resource graph is incomplete');
    return { ...relation, target: relativeTarget(owner, target) + relation.resolvedTarget.slice(source.length) };
  };
  const parts = [...copied].map(part => {
    const partPath = assigned.get(part);
    const relationships = Object.freeze(pptxRelationshipsFor(sourceModel, part).map(item => Object.freeze(dependency(item, partPath))));
    if (relationships.length) updateOoxmlRelationships(graphEntries, partPath, { upsert: relationships });
    return Object.freeze({ partPath, mimeType: overrides[partPath], dataBase64: Buffer.from(fragment.get(part)).toString('base64'),
      relationships });
  });
  const packageModel = parseOoxmlPackageModel(sourceEntries);
  const usedIds = new Set(pptxRelationshipsFor(packageModel, slide.partPath).map(item => item.id));
  for (const edit of ast.shapeStructureEdits) {
    if (['insertClipboardShapes', 'paintClipboardFormat'].includes(edit.kind) && edit.slideId === slide.id) {
      for (const relation of edit.relationships) usedIds.add(relation.id);
    }
  }
  const relationIds = new Map();
  const relationships = [];
  let nextId = 0;
  for (const relation of incoming) {
    let mapped;
    if (isSlide(relation)) {
      const previous = relationTarget(relation);
      const target = previous === manifest.slidePart ? slide.partPath : previous;
      if (target !== slide.partPath && (!command.sameDocument || !ast.presentation.slides.some(item => item.partPath === target))) continue;
      mapped = { ...relation, target: relativeTarget(slide.partPath, target) + relation.resolvedTarget.slice(previous.length),
        resolvedTarget: target + relation.resolvedTarget.slice(previous.length) };
    } else {
      mapped = dependency(relation, slide.partPath);
      if (relation.targetMode === 'Internal') {
        const source = relationTarget(relation);
        mapped.resolvedTarget = assigned.get(source) + relation.resolvedTarget.slice(source.length);
      }
    }
    let id;
    do { id = 'rIdMokrewPaste' + rootId + '_' + (++nextId); } while (usedIds.has(id));
    usedIds.add(id);
    relationIds.set(relation.id, id);
    relationships.push(Object.freeze({ ...mapped, id }));
  }
  updateOoxmlContentTypes(graphEntries, { overrides });
  const model = parseOoxmlPackageModel(graphEntries);
  for (const relation of relationships) {
    if (isSlide(relation) && !graphEntries.has(relation.resolvedTarget)) {
      // A slide staged in the destination still resolves as a current native action target.
      graphEntries.set(relation.resolvedTarget, sourceEntries.get(relation.resolvedTarget) ?? new Uint8Array());
    }
  }
  return { parts, relationships, relationIds, entries: graphEntries, model, destinationModel: packageModel };
}

function pasteTiming(slide, timing, source, ids, relationships, profile, brushTarget) {
  copyNamespaces(timing, [source]);
  remapRelationshipAttributes(timing, profile.relationshipAttributes, relationships);
  const frame = ooxmlElement(ooxmlName(slide.timingPrefix ?? 'p', 'sld', profile.presentationml),
    slide.timingAttributes ?? [], slide.timing ? [cloneOoxmlNode(slide.timing)] : []);
  const positions = brushTarget && replacePaintedTiming(frame, brushTarget);
  mergeSelectedTiming(timing, frame, ids, copyNamespaces, positions || undefined);
  const [effective] = processMarkupCompatibility({ kind: 'document', children: [frame] }, SUPPORTED_PPTX_NAMESPACES).children;
  return capturePptxTiming(firstChild(frame, 'timing'), firstChild(effective, 'timing'));
}

function flattenDrawings(elements) {
  return elements.flatMap(item => [item, ...(item.embeddedObject?.fallback ? [item.embeddedObject.fallback] : []),
    ...flattenDrawings(item.children ?? [])]);
}
