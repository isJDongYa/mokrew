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
import { omitUndefined, isList } from '@mokrew/contracts/field-values';
import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import { Buffer } from 'node:buffer';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxModel3d, PptxModel3dSource } from '../ast/model3d.js';

export const pptxModel3dNamespace = 'http://schemas.microsoft.com/office/drawing/2017/model3d';
const modelRelationship = 'http://schemas.microsoft.com/office/2017/06/relationships/model3d';
const modelGlbMime = 'model/gltf-binary';
const modelContentTypes = new Set([modelGlbMime, 'model/gltf.binary']);
const mc = OOXML_NAMESPACE.markupCompatibility;

type Element = { name: { namespaceUri: string; localName: string } };
type Relationship = { id: string; type: string; target: string; targetMode: string; resolvedTarget?: string };
type ModelSource = { entries: ReadonlyMap<string, Uint8Array>; relationshipMap: ReadonlyMap<string, Relationship>;
  contentTypes: OoxmlContentTypesModel; relationshipNamespace: string; addResource: (part: string, mime?: string) => string | undefined };
type Role = 'embedded' | 'linked';
type Kind = 'model' | 'image' | 'attribution';

const children = (node: Element | undefined, namespace?: string, name?: string): Element[] =>
  node ? childOoxmlElements(node, namespace, name) : [];
const read = (node: Element | undefined, local: string): string | undefined => getOoxmlAttribute(node, '', local);

function shapeId(node: Element, namespace: string): string | undefined {
  const properties = children(node, namespace, node.name.localName === 'pic' ? 'nvPicPr' : 'nvGraphicFramePr')[0];
  return read(children(properties, namespace, 'cNvPr')[0], 'id');
}

function validGlb(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 20) return false;
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const jsonSize = data.getUint32(12, true);
  return data.getUint32(0, true) === 0x46546c67 && data.getUint32(4, true) === 2
    && data.getUint32(8, true) === bytes.byteLength && data.getUint32(16, true) === 0x4e4f534a
    && jsonSize > 0 && jsonSize % 4 === 0 && jsonSize <= bytes.byteLength - 20;
}

function sourceReference(source: ModelSource, relationshipId: string | undefined, kind: Kind, role?: Role): PptxModel3dSource | undefined {
  if (relationshipId === undefined) return undefined;
  const relation = source.relationshipMap.get(relationshipId);
  const expectedType = kind === 'model' ? modelRelationship
    : kind === 'image' ? source.relationshipNamespace + '/image' : relation?.type;
  const validRelationship = Boolean(relation && relation.type === expectedType && (role === undefined
    || relation.targetMode === (role === 'embedded' ? 'Internal' : 'External')));
  const partPath = validRelationship && relation?.targetMode === 'Internal' ? relation.resolvedTarget : undefined;
  const bytes = partPath ? source.entries.get(partPath) : undefined;
  const contentType = partPath ? ooxmlContentTypeForPart(source.contentTypes, partPath) : undefined;
  const mimeType = kind === 'model' && bytes && contentType && modelContentTypes.has(contentType) && validGlb(bytes)
    ? modelGlbMime : kind === 'image' && bytes && contentType?.startsWith('image/') ? contentType : undefined;
  return Object.freeze(omitUndefined({
    relationshipId, relationshipType: relation?.type, targetMode: relation?.targetMode, target: relation?.target,
    validRelationship, partPath, contentType, byteLength: bytes?.byteLength,
    resourceId: partPath && mimeType ? source.addResource(partPath, mimeType) : undefined,
  }));
}

function sources(node: Element | undefined, source: ModelSource, kind: Kind) {
  return Object.freeze(omitUndefined({
    embedded: sourceReference(source, getOoxmlAttribute(node, source.relationshipNamespace, 'embed'), kind, 'embedded'),
    linked: sourceReference(source, getOoxmlAttribute(node, source.relationshipNamespace, 'link'), kind, 'linked'),
  }));
}

function defaultSource(source: ReturnType<typeof sources>) {
  return source.embedded?.validRelationship ? source.embedded : source.linked?.validRelationship ? source.linked : source.embedded ?? source.linked;
}

const embeddedAnimation = 'http://schemas.microsoft.com/office/drawing/2018/animation/model3d';
const animation = 'http://schemas.microsoft.com/office/drawing/2018/animation';
const timeOffset = /^\d+(?:\.\d+)?(?:h|min|s|ms|µs|ns)?$/iu;

function modelAnimationSites(model: Element) {
  const list = children(model,pptxModel3dNamespace,'extLst')[0];
  const extensions = children(list).filter(item => item.name.localName === 'ext' &&
    (item.name.namespaceUri === OOXML_NAMESPACE.drawingml || item.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml));
  const entries = extensions.flatMap(item => children(item,embeddedAnimation));
  const poster = entries.find(item => item.name.localName === 'posterFrame');
  const clip = entries.find(item => item.name.localName === 'embedAnim');
  const properties = children(clip,embeddedAnimation,'animPr')[0] ?? children(clip,animation,'animPr')[0];
  return omitUndefined({ list, poster, clip, properties });
}

function readAnimations({ poster, clip, properties }: ReturnType<typeof modelAnimationSites>, bytes: Uint8Array | undefined) {
  if (!poster && !clip) return {};
  // Only inspect the GLB JSON directory. Never open glTF resource URIs.
  let clips: unknown[] | undefined;
  if (bytes && validGlb(bytes)) {
    const size = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(12,true);
    if (size <= 4 * 1024 * 1024) try {
      const index: unknown = JSON.parse(Buffer.from(bytes.buffer, bytes.byteOffset + 20, size).toString('utf8'));
      clips = index && typeof index === 'object' && 'animations' in index && isList(index.animations) ? index.animations : [];
    } catch { /* The model stays opaque. */ }
  }
  const reference = (entry: Element | undefined) => {
    const id = read(entry,'animId');
    if (!id || !/^\d+$/u.test(id) || Number(id)>0xffffffff) return;
    const animationId = Number(id);
    const target = clips?.[animationId];
    const status = !bytes ? 'missing-model' as const : !clips ? 'unknown' as const :
      !target || typeof target !== 'object' ? 'missing-clip' as const : 'matched' as const;
    const clipName = target && typeof target === 'object' && 'name' in target && typeof target.name === 'string'
      ? target.name.slice(0,1024) : undefined;
    return { animationId, status, ...(clipName ? { clipName } : {}) };
  };
  const posterRef = reference(poster), clipRef = reference(clip);
  const frame = read(poster,'frame');
  const props: Record<string,string> = {};
  for (const key of ['name','count','auto','length','offset','st','end']) {
    const value = read(properties,key);
    if (value !== undefined && (['name','count','auto'].includes(key) || timeOffset.test(value))) props[key]=value;
  }
  return {
    ...(posterRef && frame && /^\d+$/u.test(frame) && Number(frame)<=100000 ?
      { posterFrame:Object.freeze({ ...posterRef, frame:Number(frame)/1000 }) } : {}),
    ...(clipRef && props.length ? { embeddedAnimation:Object.freeze({ ...clipRef, properties:Object.freeze(props) }) } : {}),
  };
}

export function describePptxModel3d(model: Element, source: ModelSource): PptxModel3d {
  const native = sources(model, source, 'model');
  const primary = defaultSource(native);
  const a = source.relationshipNamespace === OOXML_NAMESPACE.strictRelationshipAttributes
    ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const { raster, blip, attribution, animation } = modelSites(model, a);
  const rasterSources = sources(blip, source, 'image');
  const image = defaultSource(rasterSources);
  return Object.freeze(omitUndefined({
    ...readAnimations(animation, native.embedded?.resourceId ? source.entries.get(native.embedded.resourceId) : undefined),
    relationshipId: primary?.relationshipId,
    relationshipType: primary?.relationshipType,
    targetMode: primary?.targetMode,
    partPath: primary?.partPath, contentType: primary?.contentType, byteLength: primary?.byteLength,
    externalTarget: native.linked?.validRelationship ? native.linked.target : undefined,
    resourceId: native.embedded?.resourceId, sources: native,
    attribution: sourceReference(source, getOoxmlAttribute(attribution, source.relationshipNamespace, 'id'), 'attribution'),
    raster: raster ? Object.freeze(omitUndefined({
      relationshipId: image?.relationshipId, partPath: image?.partPath, mimeType: image?.contentType,
      renderer: read(raster, 'rName'), rendererVersion: read(raster, 'rVer'), resourceId: rasterSources.embedded?.resourceId,
      sources: rasterSources,
    })) : undefined,
  }));
}

// The model and its preview share one owner. Only grant that owner the
// exact XML nodes visited while reading the model, never its entire namespace.
export type PptxModel3dDisplay = ReturnType<typeof inspectModel>['display'];
const modelReaders = new WeakMap<Element, ReturnType<typeof inspectModel>>();
export function modelSites(node: Element, a: string) {
  const cached = modelReaders.get(node);
  if (cached?.drawing === a) return cached;
  const syntax = inspectModel(node, a);
  modelReaders.set(node, syntax);
  return syntax;
}

function inspectModel(node: Element, a: string) {
  const seen = new Set<Element>([node]);
  function child(p: Element | undefined, name: string) {
    const item = children(p, pptxModel3dNamespace, name)[0];
    if (item) seen.add(item);
    return item;
  }
  function display(node: Element) {
    const properties = (parent: Element | undefined, names: string[]) => {
      if (!parent) return;
      return Object.freeze(Object.fromEntries(names.flatMap(key => {
        const value = read(parent, key);
        return value === undefined ? [] : [[key, value.slice(0, 128)]];
      })));
    };
    const camera = child(node, 'camera'), transform = child(node, 'trans');
    const xyz = ['x', 'y', 'z'], vector = ['dx', 'dy', 'dz'];
    const ratio = (part: Element | undefined) => properties(part, ['n', 'd']);
    const viewport = child(node, 'objViewport') ?? child(node, 'winViewport');
    const projection = child(camera, 'orthographic');
    const scaling = child(transform, 'scale');
    const lights = children(node, pptxModel3dNamespace).filter(light =>
      ['ambientLight', 'ptLight', 'spotLight', 'dirLight', 'unkLight'].includes(light.name.localName));
    return Object.freeze({
      camera: camera && Object.freeze({
        position: properties(child(camera, 'pos'), xyz), up: properties(child(camera, 'up'), ['dx', 'dy', 'dz']),
        lookAt: properties(child(camera, 'lookAt'), xyz), perspective: properties(child(camera, 'perspective'), ['fov']),
        orthographic: projection && Object.freeze({ ...properties(projection, ['zoom']), size: ratio(child(projection, 'sz')) }),
      }),
      transform: transform && Object.freeze({
        units: ratio(child(transform, 'meterPerModelUnit')),
        preTranslation: properties(child(transform, 'preTrans'), vector),
        scale: scaling && Object.freeze({ x: ratio(child(scaling, 'sx')), y: ratio(child(scaling, 'sy')), z: ratio(child(scaling, 'sz')) }),
        rotation: properties(child(transform, 'rot'), ['ax', 'ay', 'az']),
        postTranslation: properties(child(transform, 'postTrans'), vector),
      }),
      viewport: viewport && Object.freeze({ kind: viewport.name.localName, ...properties(viewport, ['viewportSz']) }),
      ...(lights.length > 32 ? { lightCount: lights.length } : {}),
      lighting: Object.freeze(lights.slice(0, 32).map(light => {
        seen.add(light);
        const color = children(child(light, 'clr'), a).find(input =>
          ['srgbClr', 'scrgbClr', 'hslClr', 'schemeClr', 'prstClr', 'sysClr'].includes(input.name.localName));
        if (color) seen.add(color);
        return Object.freeze({
          kind: light.name.localName, ...properties(light, ['enabled', 'rad', 'spotAng', 'angularRad']),
          color: color && Object.freeze({ kind: color.name.localName,
            ...properties(color, ['val', 'r', 'g', 'b', 'hue', 'sat', 'lum', 'lastClr']) }),
          illuminance: ratio(child(light, 'illuminance')), intensity: ratio(child(light, 'intensity')),
          position: properties(child(light, 'pos'), xyz), lookAt: properties(child(light, 'lookAt'), xyz),
        });
      })),
    });
  }
  const view = display(node);
  const shape = child(node, 'spPr'), raster = child(node, 'raster'), blip = child(raster, 'blip');
  const attribution = child(node, 'attrSrcUrl'), animation = modelAnimationSites(node);
  for (const element of Object.values(animation)) if (element) seen.add(element);
  // Properties and raster effects use ordinary DrawingML. Extension slots
  // are checked separately, including every sibling of a registered item.
  const complete = [...seen].every(parent => parent.name.namespaceUri === a || children(parent).every(item => {
    if (parent === animation.list) return item.name.namespaceUri === a && item.name.localName === 'ext';
    if (parent === shape || parent === blip) return item.name.namespaceUri === a;
    return seen.has(item);
  }));
  return { drawing: a, seen, complete, display: view, raster, blip, attribution, animation };
}

export function readPptxSlideModels(slide: Element, presentationNamespace: string, source: ModelSource) {
  const group = (node: Element) =>
    node.name.namespaceUri === presentationNamespace && ['spTree', 'grpSp', 'cSld', 'sld'].includes(node.name.localName);
  const frame = (node: Element) => node.name.namespaceUri === presentationNamespace && node.name.localName === 'graphicFrame';
  const a = presentationNamespace === OOXML_NAMESPACE.strictPresentationml ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const output: PptxModel3d[] = [];
  function modelFor(node: Element) {
    if (!frame(node)) return undefined;
    const graphic = children(node, a, 'graphic')[0];
    const graphicData = children(graphic, a, 'graphicData')[0];
    return read(graphicData, 'uri') === pptxModel3dNamespace ? children(graphicData, pptxModel3dNamespace, 'model3d')[0] : undefined;
  }
  function leaves(node: Element, predicate: (node: Element) => boolean): Element[] {
    return children(node).flatMap(child => group(child) ? leaves(child, predicate) : predicate(child) ? [child] : []);
  }
  function record(node: Element, fallbackId?: string, pairedDrawing = false) {
    const model = modelFor(node);
    if (!model) return;
    const primaryDrawingId = shapeId(node, presentationNamespace);
    output.push(Object.freeze(omitUndefined({ drawingId: fallbackId ?? primaryDrawingId, primaryDrawingId, pairedDrawing,
      display: modelSites(model, a).display, ...describePptxModel3d(model, source) })));
  }
  function visit(node: Element) {
    if (group(node)) {
      children(node).forEach(visit);
      return;
    }
    if (node.name.namespaceUri === mc && node.name.localName === 'AlternateContent') {
      const fallback = children(node, mc, 'Fallback')[0];
      const aliases = fallback ? leaves(fallback, child => child.name.namespaceUri === presentationNamespace && child.name.localName === 'pic')
        .map(child => shapeId(child,presentationNamespace)) : [];
      for (const choice of children(node, mc, 'Choice')) {
        const frames = leaves(choice, candidate => Boolean(modelFor(candidate)));
        for (const [index, candidate] of frames.entries()) {
          const id = shapeId(candidate, presentationNamespace);
          const single = children(node).length === 2 && children(choice).length === 1 && children(choice)[0] === candidate &&
            children(fallback).length === 1 && children(fallback)[0]?.name.localName === 'pic' && aliases.length === 1 && !!aliases[0] && !!id;
          record(candidate, aliases.includes(id) ? id : aliases.length === frames.length ? aliases[index] : undefined, single);
        }
        leaves(choice, child => child.name.namespaceUri === mc && child.name.localName === 'AlternateContent').forEach(visit);
      }
      if (fallback) children(fallback).forEach(visit);
      return;
    }
    record(node);
  }
  visit(slide);
  return Object.freeze(output);
}
