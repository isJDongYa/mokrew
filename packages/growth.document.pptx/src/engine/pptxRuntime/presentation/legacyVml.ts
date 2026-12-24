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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import type { PresentationDrawing } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlPackageRelationship, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { allDescendants, attribute, elementChildren, firstChild, root } from './editorXmlSupport.js';
import { pptxRelationshipsFor } from './package.js';
import { pptxNaturalPictureSize, pptxPictureMeasurements } from './pictureResources.js';
import { readVmlClipPaths } from './vmlClipPath.js';

type LegacyContext = {
  entries: OoxmlArchiveEntries;
  packageModel: Parameters<typeof pptxRelationshipsFor>[0];
  relationships: readonly OoxmlPackageRelationship[];
  addResource: (name: string, mime?: string) => string;
};
type Bounds = Parameters<typeof readVmlClipPaths>[1];
type Clip = { path: string; bounds: Bounds; coordinates: Bounds; outlines: readonly string[] };
type LegacyShape = Readonly<{
  shapeId?: string;
  kind: string;
  bounds?: Bounds;
  clips?: readonly Clip[];
  hidden: boolean;
  rotation: number;
  title?: string;
  image?: ReturnType<typeof embeddedAsset>;
  originalStyle?: string;
}>;
type ShapeReference = { shape: LegacyShape; drawingPart: string; drawingRelationshipId: string };

const vml = 'urn:schemas-microsoft-com:vml';
const office = 'urn:schemas-microsoft-com:office:office';
const activeX = 'http://schemas.microsoft.com/office/2006/activeX';
const shapeKinds = new Set(['shape', 'rect', 'roundrect', 'oval', 'image']);
const absoluteUnits = Object.freeze({ pt: 12_700, px: 9_525, in: 914_400, cm: 360_000, mm: 36_000, pc: 152_400 });
const pictureExtensions: Readonly<Record<string, string>> = Object.freeze({ png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff' });
const attr = (item: OoxmlXmlElement | undefined, namespace: string, name: string) => getOoxmlAttribute(item, namespace, name);
const relationshipId = (item: OoxmlXmlElement | undefined, name = 'id') => item?.attributes.find(attribute =>
  attribute.name.localName === name && attribute.name.namespaceUri.endsWith('/relationships'))?.value;

function xmlRoot(entries: OoxmlArchiveEntries, part: string) {
  try { return root(parseOoxmlXml(readArchiveText(entries, part), part)) }
  catch { return undefined }
}

function styleMap(element: OoxmlXmlElement) {
  return new Map((attribute(element, 'style') ?? '').split(';').flatMap(entry => {
    const index = entry.indexOf(':');
    return index > 0 ? [[entry.slice(0, index).trim().toLowerCase(), entry.slice(index + 1).trim()]] : [];
  }));
}

function readLength(value: string | undefined, extent: number, viewport?: number, origin = 0, position = false) {
  const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(pt|px|in|cm|mm|pc|%)?$/iu.exec(value ?? '');
  if (!match) return undefined;
  const magnitude = Number(match[1]);
  const unit = match[2]?.toLowerCase();
  const multiplier = Object.entries(absoluteUnits).find(([name]) => unit === name)?.[1];
  const emu = unit === '%' ? magnitude * extent / 100
    : unit ? magnitude * (multiplier ?? NaN)
      : viewport ? (magnitude - (position ? origin : 0)) * extent / viewport : magnitude * absoluteUnits.px;
  return Number.isFinite(emu) && Math.abs(emu) <= 2_147_483_647 ? Math.round(emu) : undefined;
}

function coordinates(value: string | undefined, fallbackX: number, fallbackY: number): [number, number] {
  const pair = String(value ?? '').trim().split(/[\s,]+/u).map(Number);
  return pair.length === 2 && pair.every(Number.isFinite) && pair[0] !== undefined && pair[1] !== undefined ? [pair[0], pair[1]] : [fallbackX, fallbackY];
}

function boundsFor(style: Map<string, string>, base: Bounds, viewport?: Bounds) {
  const x = readLength(style.get('left') ?? style.get('margin-left'), base.width, viewport?.width, viewport?.x, true) ?? 0;
  const y = readLength(style.get('top') ?? style.get('margin-top'), base.height, viewport?.height, viewport?.y, true) ?? 0;
  const width = readLength(style.get('width'), base.width, viewport?.width);
  const height = readLength(style.get('height'), base.height, viewport?.height);
  return width !== undefined && width > 0 && height !== undefined && height > 0 ? Object.freeze({ x: base.x + x, y: base.y + y, width, height }) : undefined;
}

function embeddedAsset(context: LegacyContext, relations: readonly OoxmlPackageRelationship[], id: string | undefined) {
  const relation = relations.find(item => item.id === id && item.type.endsWith('/image') && item.targetMode === 'Internal');
  const partPath = relation?.resolvedTarget;
  const bytes = partPath && context.entries.get(partPath);
  if (!bytes) return undefined;
  const mime = ooxmlContentTypeForPart(context.packageModel.contentTypes, partPath)
    ?? pictureExtensions[partPath.split('.').at(-1)?.toLowerCase() ?? ''];
  if (!mime?.startsWith('image/')) return undefined;
  const measurements = pptxPictureMeasurements(bytes, mime);
  return Object.freeze({
    relationshipId: id, partPath, mime, resourceId: context.addResource(partPath, mime),
    ...(measurements ? { pixels: Object.freeze({ width: measurements.width, height: measurements.height }) } : {}),
    naturalSize: pptxNaturalPictureSize(bytes, mime),
  });
}

function readShapes(node: OoxmlXmlElement | undefined, context: LegacyContext, relations: readonly OoxmlPackageRelationship[], base: Bounds, viewport?: Bounds, clips: readonly Clip[] = [], depth = 0): LegacyShape[] {
  if (depth > 24) return [];
  return elementChildren(node).flatMap(element => {
    if (element.name.namespaceUri !== vml) return [];
    const kind = element.name.localName;
    if (kind !== 'group' && !shapeKinds.has(kind)) return [];
    const style = styleMap(element);
    const bounds = boundsFor(style, base, viewport);
    if (kind === 'group') {
      if (!bounds) return [];
      const [x, y] = coordinates(attribute(element, 'coordorigin'), 0, 0);
      const [width, height] = coordinates(attribute(element, 'coordsize'), 1000, 1000);
      const space = Object.freeze({ x, y, width: Math.max(1, width), height: Math.max(1, height) });
      const source = elementChildren(element, 'clippath').find(child => child.name.namespaceUri === office);
      const path = attr(source, office, 'v');
      const clip = path ? Object.freeze({ path, bounds, coordinates: space,
        outlines: Object.freeze(readVmlClipPaths(path, space) ?? []) }) : undefined;
      return readShapes(element, context, relations, bounds, space, clip ? [...clips, clip] : clips, depth + 1);
    }
    const shapeId = attr(element, office, 'spid') || attribute(element, 'id');
    const image = elementChildren(element).find(child => child.name.namespaceUri === vml && child.name.localName === 'imagedata');
    const imagePart = embeddedAsset(context, relations, relationshipId(image) ?? attr(image, office, 'relid'));
    const rotation = Number(style.get('rotation') ?? 0);
    return [Object.freeze({
      ...optionalField('shapeId', shapeId), kind, ...optionalField('bounds', bounds), ...(clips.length ? { clips: Object.freeze(clips) } : {}), hidden: ['hidden', 'collapse'].includes(style.get('visibility') ?? '') || style.get('display') === 'none',
      rotation: Number.isFinite(rotation) ? rotation : 0, ...optionalField('title', attribute(element, 'alt') ?? attr(image, office, 'title')),
      ...optionalField('image', imagePart), ...optionalField('originalStyle', attribute(element, 'style')),
    })];
  });
}

function controlPersistence(context: LegacyContext, relation: OoxmlPackageRelationship | undefined) {
  const partPath = relation?.targetMode === 'Internal' ? relation.resolvedTarget : undefined;
  if (!partPath || !context.entries.has(partPath)) return undefined;
  const element = xmlRoot(context.entries, partPath);
  if (element?.name.namespaceUri !== activeX || element?.name.localName !== 'ocx') return Object.freeze({ partPath });
  const binary = pptxRelationshipsFor(context.packageModel, partPath).find(item =>
    item.id === relationshipId(element) && item.targetMode === 'Internal' && item.type.endsWith('/activeXControlBinary'));
  return Object.freeze({
    partPath, classId: attr(element, activeX, 'classid'), persistence: attr(element, activeX, 'persistence'),
    properties: Object.freeze(elementChildren(element, 'ocxPr').filter(item => item.name.namespaceUri === activeX)
      .map(item => Object.freeze({ name: attr(item, activeX, 'name'), value: attr(item, activeX, 'value') }))),
    ...(binary && context.entries.has(binary.resolvedTarget) ? { binaryPart: binary.resolvedTarget,
      binaryByteLength: context.entries.get(binary.resolvedTarget)?.byteLength } : {}),
  });
}

function legacyShapeKey(id: string): string;
function legacyShapeKey(id: string | undefined): string | undefined;
function legacyShapeKey(id: string | undefined) {
  return id?.replace(/^_x0000_s(?=\d+$)/iu, '');
}

function shapeReferences(shapeTree: OoxmlXmlElement | undefined, byShape: ReadonlyMap<string, ShapeReference>) {
  return allDescendants(shapeTree).filter(node =>
    node.name.namespaceUri === OOXML_NAMESPACE.presentationml && node.name.localName === 'cNvPr',
  ).flatMap(node => elementChildren(firstChild(node, 'extLst'), 'ext').flatMap(extension =>
    elementChildren(extension).flatMap(child => {
      const { namespaceUri, localName } = child.name;
      if (!(namespaceUri === OOXML_NAMESPACE.drawingLegacyCompatibility && localName === 'legacyDrawing')
        && !(namespaceUri === OOXML_NAMESPACE.drawing2010 && localName === 'compatExt')) return [];
      const legacyShapeId = attr(child, '', 'spid');
      if (!legacyShapeId) return [];
      return [Object.freeze({ drawingId: attr(node, '', 'id'), legacyShapeId, namespaceUri,
        name: attr(node, '', 'name'), reference: byShape.get(legacyShapeKey(legacyShapeId)) })];
    }),
  ));
}

export function readLegacyPptx(context: LegacyContext, commonSlide: OoxmlXmlElement | undefined, slideSize: {width: number; height: number}, parsePicture: (element: OoxmlXmlElement) => PresentationDrawing | undefined) {
  const drawings = context.relationships.filter(relation => relation.type.endsWith('/vmlDrawing')
    && relation.targetMode === 'Internal' && context.entries.has(relation.resolvedTarget)).map(relation => {
    const partPath = relation.resolvedTarget;
    const element = xmlRoot(context.entries, partPath);
    const relations = pptxRelationshipsFor(context.packageModel, partPath);
    return Object.freeze({ partPath, relationshipId: relation.id,
      shapes: Object.freeze(readShapes(element, context, relations, { x: 0, y: 0, ...slideSize })) });
  });
  const byShape = new Map<string, ShapeReference>();
  for (const drawing of drawings) for (const shape of drawing.shapes) {
    const id = legacyShapeKey(shape.shapeId);
    if (id) byShape.set(id, Object.freeze({ shape, drawingPart: drawing.partPath, drawingRelationshipId: drawing.relationshipId }));
  }
  const references = shapeReferences(firstChild(commonSlide, 'spTree'), byShape);
  const preview: Readonly<{ type:string; id:string; name?:string; description?:string;
    bounds:NonNullable<LegacyShape['bounds']>; rotation?:number; resourceId?:string;
    naturalSize?:{width:number;height:number}; mimeType?:string; legacyVml:true; legacyVmlClips?:LegacyShape['clips'] }>[] = [];
  const declared = firstChild(commonSlide, 'controls');
  const controls = elementChildren(declared, 'control').map((node, index) => {
    const id = relationshipId(node);
    const relationship = context.relationships.find(candidate => candidate.id === id && candidate.type.endsWith('/control'));
    const persistence = controlPersistence(context, relationship);
    const shapeId = attribute(node, 'spid');
    const shape = shapeId && byShape.get(legacyShapeKey(shapeId))?.shape || undefined;
    const title = attribute(node, 'name') || shape?.title || '';
    const pictureNode = firstChild(node, 'pic');
    const authored = pictureNode ? parsePicture(pictureNode) : undefined;
    const projected = authored?.resourceId ? authored : shape?.image?.resourceId && shape.bounds ? {
      type: 'image', bounds: shape.bounds, rotation: shape.rotation, resourceId: shape.image.resourceId,
      naturalSize: shape.image.naturalSize, mimeType: shape.image.mime,
    } : undefined;
    if (!shape?.hidden && projected) {
      preview.push(Object.freeze(omitUndefined({ ...projected, id: 'legacy:' + index, name: title,
        description: title || shape?.title, legacyVml: true as const, ...(shape?.clips ? { legacyVmlClips: shape.clips } : {}) })));
    }
    return Object.freeze({
      name: title, shapeId, relationshipId: id, showAsIcon: ['1', 'true'].includes(attribute(node, 'showAsIcon') ?? ''),
      persistence,
    });
  });
  const renderedControls = new Set(controls.map(({ shapeId }) => legacyShapeKey(shapeId)));
  const renderedReferences = new Set<string | undefined>();
  for (const { name, legacyShapeId, reference } of references) {
    const key = legacyShapeKey(legacyShapeId);
    const shape = reference?.shape;
    if (renderedControls.has(key) || renderedReferences.has(key) || !shape?.image?.resourceId || !shape.bounds || shape.hidden) continue;
    renderedReferences.add(key);
    preview.push(Object.freeze(omitUndefined({ type: 'image', id: 'legacy:drawing:' + key, name: name || shape.title,
      description: name || shape.title, bounds: shape.bounds, rotation: shape.rotation, resourceId: shape.image.resourceId,
      naturalSize: shape.image.naturalSize, mimeType: shape.image.mime, legacyVml: true as const,
      ...(shape.clips ? { legacyVmlClips: shape.clips } : {}) })));
  }
  return !drawings.length && !controls.length && !references.length ? undefined : Object.freeze({
    drawings: Object.freeze(drawings), controls: Object.freeze(controls), references: Object.freeze(references), preview: Object.freeze(preview),
  });
}
