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
import { optionalField, isObject } from '@mokrew/contracts/field-values';
import { posix } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import {
  emptyPictureFillBounds, normalizePictureFillPlacement, type PictureFillAsset,
  type ShapePictureFill, type PictureFillProjection,
} from '../ast/pictureFills.js';
import { IMAGE_FORMATS, isPptxImageMimeType } from '../presentation/editorConstants.js';
import { imageBytes } from '../presentation/editorSlideLifecycle.js';
import { pptxNaturalPictureSize } from '../presentation/pictureResources.js';

type NodeMeta = ReturnType<typeof createNodeMeta>;
type Shape = Readonly<{
  id: string;
  type: string;
  fill?: import('../presentationTypes.js').PresentationDrawing['fill'] | PictureFillProjection;
  children?: readonly Shape[];
  locks?: { readonly noSelect?: boolean };
  meta?: NodeMeta;
}>;
type Slide = Readonly<{ id: string; partPath: string; elements: readonly Shape[]; directElements?: readonly Shape[] }>;
type Snapshot = {
  readonly meta: NodeMeta;
  readonly presentation: { readonly partPath: string; readonly meta: NodeMeta; readonly slides: readonly Slide[] };
  readonly source: {
    readonly parts: readonly { readonly partPath: string }[];
    readonly relationshipSets: readonly {
      readonly sourcePart: string;
      readonly relationships: readonly { readonly id: string }[];
    }[];
  };
  readonly resourcePaths: readonly string[];
  readonly resourceMimeTypes?: Readonly<Record<string, string>>;
  readonly pictureFillAssets?: Readonly<Record<string, PictureFillAsset>>;
  readonly dirtyNodeIds: readonly string[];
  readonly dirtyFields: Readonly<Record<string, readonly string[]>>;
};
type Command = {
  readonly slideId: string;
  readonly shapeId: string;
  readonly fill?: {
    readonly kind?: string; readonly mode?: unknown; readonly mimeType?: unknown; readonly dataBase64?: unknown;
    readonly transparency?: unknown; readonly crop?: unknown;
  };
};

export function editPptxShapePictureFill<T extends Snapshot>(ast: T, command: Command) {

  const slide = ast.presentation.slides.find(item => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const shape = findShape(slide.elements, command.shapeId);
  if (!shape) throw new Error('PPTX shape was not found: ' + command.shapeId);
  if (shape.type !== 'shape') throw new TypeError('PPTX picture fill requires a drawing shape');
  if (shape.locks?.noSelect) throw new Error('PPTX picture fill is locked (noSelect): ' + shape.id);

  const previous = shape.fill?.kind === 'image' ? shape.fill : undefined;
  const input = command.fill;
  if (!input || typeof input !== 'object') throw new TypeError('PPTX picture fill requires a tile or stretch mode');
  const updating = input.dataBase64 === undefined && input.mode === undefined
    && (input.transparency !== undefined || input.crop !== undefined);
  if (input.dataBase64 === undefined) {
    const direct = findShape(slide.directElements ?? slide.elements, shape.id)?.fill;
    if (!previous || direct?.kind !== 'image') throw new Error('PPTX object has no picture fill to update');
  }
  const { fill, asset } = updating ? {fill:previous,asset:undefined} : stagePptxPictureFill(ast, slide, previous, input, {
    placement:normalizePictureFillPlacement(input), partStem: 'mokrew-fill-' + slide.id + '-' + shape.id,
    relationshipStem: 'rIdMokrewPictureFill' + shape.id,
  });
  if (!fill) throw new Error('PPTX object has no picture fill to update');
  const nextFill = editPictureFillProperties(fill,input);
  if (isDeepStrictEqual(previous, nextFill)) return undefined;

  const nodeId = 'pptx:shape:' + slide.id + ':' + shape.id;
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const targetMeta = createNodeMeta({
    nodeId, ...shape.meta, dirtyState: shape.meta?.dirtyState === 'created' ? 'created' : 'modified',
  });
  const slideWithFill = Object.freeze({
    ...slide,
    elements: setShapeFill(slide.elements, shape.id, nextFill, targetMeta),
    ...(slide.directElements ? { directElements: setShapeFill(slide.directElements, shape.id, nextFill) } : {}),
  });
  const partPath = nextFill.partPath;
  const result = Object.freeze({
    ...ast, meta,
    presentation: Object.freeze({
      ...ast.presentation, meta, slides: Object.freeze(ast.presentation.slides.map(item => item === slide ? slideWithFill : item)),
    }),
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    dirtyFields: Object.freeze({
      ...ast.dirtyFields,
      [nodeId]: Object.freeze([...new Set([...(ast.dirtyFields[nodeId] ?? []), 'pictureFill',
        ...(!updating ? ['pictureFillPlacement'] : []),
        ...(input.transparency !== undefined ? ['pictureFillOpacity'] : []),
        ...(input.crop !== undefined ? ['pictureFillCrop'] : [])])]),
    }),
    ...(asset && partPath ? {
      pictureFillAssets: Object.freeze({ ...ast.pictureFillAssets, [partPath]: asset }),
      resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, partPath])].sort()),
      resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, [partPath]: asset.mimeType }),
    } : {}),
  });
  return Object.freeze({
    ast: result,
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property: 'fill', before: shape.fill, after: nextFill })]),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: 'presentation.setShapePictureFill' }),
  });
}

function editPictureFillProperties(fill: PictureFillProjection, input: NonNullable<Command['fill']>): PictureFillProjection {
  const percent = (value:unknown) => {
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0 || value > 100)
      throw new RangeError('PPTX picture fill percentages must be between 0 and 100');
    return Math.round(value * 1000) / 1000;
  };
  let next = fill;
  if (input.transparency !== undefined) {
    if (fill.layeredOpacity) throw new Error('PPTX picture fill has multiple opacity effects');
    next = Object.freeze({...next, transparency:percent(input.transparency)});
  }
  if (input.crop !== undefined) {
    const crop=input.crop;
    const keys={left:'l', top:'t', right:'r', bottom:'b'} as const;
    const current = {...(fill.sourceBounds ?? emptyPictureFillBounds)};
    if (!isObject(crop) || !Object.keys(crop).length)
      throw new TypeError('PPTX picture fill crop must specify at least one edge');
    for (const [edge,value] of Object.entries(crop)) {
      if (edge !== 'left' && edge !== 'top' && edge !== 'right' && edge !== 'bottom') throw new TypeError('Unknown PPTX picture fill crop edge');
      current[keys[edge]]=percent(value);
    }
    if (current.l + current.r >= 100 || current.t + current.b >= 100)
      throw new RangeError('PPTX picture fill crop removes the whole image');
    next = Object.freeze({...next,sourceBounds:Object.freeze(current)});
  }
  return next;
}

function findShape(elements: readonly Shape[], id: string): Shape | undefined {
  for (const element of elements) {
    if (element.id === id) return element;
    const nested = element.children && findShape(element.children, id);
    if (nested) return nested;
  }
  return undefined;
}

function setShapeFill(elements: readonly Shape[], id: string, fill: PictureFillProjection, meta?: NodeMeta): readonly Shape[] {
  let changed = false;
  const items = elements.map(element => {
    if (element.id === id) {
      changed = true;
      return Object.freeze({ ...element, fill, ...(meta ? { meta } : {}) });
    }
    const children = element.children && setShapeFill(element.children, id, fill, meta);
    if (children === element.children) return element;
    changed = true;
    return Object.freeze({ ...element, ...optionalField('children', children) });
  });
  return changed ? Object.freeze(items) : elements;
}

export function stagePptxPictureFill(ast: Snapshot, slide: Pick<Slide, 'partPath' | 'id'>, previous: PictureFillProjection | undefined,
  input: NonNullable<Command['fill']>, options: {
    placement: ReturnType<typeof normalizePictureFillPlacement>;
    partStem: string;
    relationshipStem: string;
  }): { fill: ShapePictureFill; asset?: PictureFillAsset } {
  if (input.dataBase64 === undefined) {
    if (!previous) throw new Error('PPTX object has no picture fill to update');
    const { tile, stretchBounds, ...liveFill } = previous;
    return { fill: Object.freeze({ ...liveFill, ...options.placement }) };
  }
  const bytes = imageBytes(input);
  const mimeType = input.mimeType;
  if (!isPptxImageMimeType(mimeType)) throw new TypeError('PPTX picture MIME type is required');
  const size = pptxNaturalPictureSize(bytes, mimeType);
  if (!size) throw new TypeError('PPTX fill picture cannot be decoded');
  const dataBase64 = Buffer.from(bytes).toString('base64');
  const priorPath = previous?.partPath;
  const staged = priorPath ? ast.pictureFillAssets?.[priorPath] : undefined;
  const sameAsset = priorPath && staged?.mimeType === mimeType && staged.dataBase64 === dataBase64;
  const partPath = sameAsset ? priorPath
    : picturePartPath(ast, options.partStem, sha256Hex(bytes), IMAGE_FORMATS[mimeType]);
  const relationshipId = sameAsset && previous.relationshipId
    ? previous.relationshipId : pictureRelationshipId(ast, slide, options.relationshipStem);
  return {
    fill: Object.freeze({
      kind: 'image', relationshipId, resourceId: partPath, partPath,
      ...size, sourceBounds: emptyPictureFillBounds, ...options.placement,
    }),
    asset: Object.freeze({ mimeType, dataBase64 }),
  };
}

function picturePartPath(ast: Snapshot, prefix: string, digest: string, extension: string): string {
  const directory = posix.join(posix.dirname(ast.presentation.partPath), 'media');
  const stem = prefix + '-' + digest.slice(0, 24);
  const occupied = new Set([...ast.source.parts.map(part => part.partPath), ...Object.keys(ast.pictureFillAssets ?? {})]);
  let index = 0;
  let candidate: string;
  do {
    candidate = posix.join(directory, stem + (index === 0 ? '' : '-' + index) + '.' + extension);
    index += 1;
  } while (occupied.has(candidate));
  return candidate;
}

function pictureRelationshipId(ast: Snapshot, slide: Pick<Slide, 'partPath' | 'id'>, base: string): string {
  const source = ast.source.relationshipSets.find(set => set.sourcePart === slide.partPath);
  const occupied = new Set(source?.relationships.map(item => item.id) ?? []);
  let candidate = base;
  for (let index = 1; occupied.has(candidate); index += 1) candidate = base + '_' + index;
  return candidate;
}
