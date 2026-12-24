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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {
  PresentationDrawing, PresentationEdit, PresentationNamespaces, PresentationSlide,
  PresentationSnapshot,
} from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { createPptxPictureMarkup, preparePptxPictureInput, replacePptxPictureBlip, writePptxPictureSourceMarkup } from '../ast/pictureCreation.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { IMAGE_FORMATS } from '../presentation/editorConstants.js';
import { relationshipReferences } from '../presentation/editorSlideLifecycle.js';
import { allocatePart, firstChildInNamespace, nonemptyString, relativeTarget, string } from '../presentation/editorXmlSupport.js';
import { parsePptxShapeTree } from '../presentation/drawingModel.js';
import { fitPptxPicture, PPTX_SVG_MIME, pptxPhysicalPictureSize } from '../presentation/pictureResources.js';
import { pptxContentPlacement, putPptxContentDrawing, withoutPptxPlaceholderShapeEdits, withPptxContentPlaceholder } from './placeholderContent.js';

type PictureInput = ReturnType<typeof preparePptxPictureInput>;
type PictureAsset = NonNullable<PresentationSnapshot['pictureAssets']>[string];

export function editPptxAstPictureSources(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: ReadonlyMap<string, Uint8Array>) {
  if (!['presentation.addImage', 'presentation.replaceImage'].includes(command.kind ?? '')) return undefined;
  if (command.imageResourceId !== undefined) {
    const path = command.imageResourceId;
    const mimeType = ast.resourceMimeTypes[path];
    if (command.dataBase64 !== undefined || command.svgBase64 !== undefined || typeof path !== 'string' ||
        !ast.resourcePaths.includes(path) || !mimeType || !Object.hasOwn(IMAGE_FORMATS, mimeType)) {
      throw new Error('当前快照没有可用的内嵌图像资源。');
    }
    const bytes = readPptxResourceBytes(ast, sourceEntries, path);
    if (!bytes) throw new Error('当前快照缺少图像内容。');
    command = { ...command, mimeType, dataBase64: Buffer.from(bytes).toString('base64') };
  }
  return stagePictureSources(ast, command, sourceEntries);
}

export function stagePptxAstPaintedPicture(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries, painted: PictureInput) {
  return stagePictureSources(ast, command, sourceEntries, painted);
}

function stagePictureSources(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries, painted?: PictureInput) {
  const insertion = command.kind === 'presentation.addImage';
  const slideIndex = ast.presentation.slides.findIndex((slide: PresentationSlide) => slide.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const current = insertion ? undefined : findDrawing(slide.elements, command.shapeId);
  if (!insertion && !painted) validateReplacement(current, command, ast, sourceEntries);
  const placement = insertion ? pptxContentPlacement(ast, slide, command, 'picture') : undefined;
  const id = placement?.id ?? current?.id;
  if (!id) throw new Error('PPTX picture is missing its shape ID');
  const asset = painted ?? preparePptxPictureInput(command);
  const preserveOriginal = !insertion && command.compressionEditData === 'retain' && !!current?.pictureSources?.original;
  const sources = prepareSources(ast, id, asset, command, sourceEntries);
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  let syntax: Readonly<OoxmlXmlElement> | undefined;
  let picture: { -readonly [K in keyof PresentationDrawing]: PresentationDrawing[K] };
  if (placement) {
    const slot = placement.bounds;
    const bounds = !placement.placeholder && command.fitImage === true ? fitPptxPicture(slot, asset.dimensions) : slot;
    const crop = placement.placeholder ? cropPictureToSlot(slot, asset.dimensions) : undefined;
    const blip = ooxmlElement(ooxmlName('a', 'blip', profile.drawingml));
    writePptxPictureSourceMarkup(blip, profile, itemAt(sources, 0).relationshipId, sources[1]?.relationshipId);
    syntax = freezePptxTextMarkup(createPptxPictureMarkup(profile, {
      id, bounds, ...optionalField('crop', crop), name: nonemptyString(command.name, 'name'), ...optionalField('description', command.alt ? string(command.alt, 'alt') : undefined),
    }, blip));
    picture = projectInsertedPicture(syntax, slide, sources, profile);
  } else {
    if (!current) throw new Error('Missing PPTX picture: ' + command.shapeId);
    const [embedded, vector] = sources.map(source => pictureReference(slide, source));
    if (!embedded || !current) throw new Error('Missing PPTX picture source');
    const original = painted || preserveOriginal ? current.pictureSources?.original : undefined;
    const originalBytes = readPptxResourceBytes(ast, sourceEntries, original?.resourceId);
    const originalSize = originalBytes && original?.mimeType ? pptxPhysicalPictureSize(originalBytes, original.mimeType) : undefined;
    const physicalSize = (asset.svg && pptxPhysicalPictureSize(asset.svg, PPTX_SVG_MIME))
      ?? originalSize ?? pptxPhysicalPictureSize(asset.bytes, embedded.mimeType);
    picture = { ...current, resourceId: embedded.resourceId, mimeType: embedded.mimeType, relationshipId: embedded.relationshipId,
      pictureSources: Object.freeze({ ...(painted || preserveOriginal ? current.pictureSources : {}), embedded,
        ...(vector ? { vector, fallbackResourceId: embedded.resourceId } : {}) }),
    };
    // The native fill is also used by later duplicates and resource lifetime
    // checks. Do not keep its old relationship IDs in the edited AST.
    if (current.pictureFillMarkup) {
      const syntax = cloneOoxmlNode(current.pictureFillMarkup.syntax);
      const blip = firstChildInNamespace(syntax, 'blip', profile.drawingml);
      if (blip) {
        replacePptxPictureBlip(blip, profile, {kind:painted ? 'paintPicture' : 'replacePicture', sources, preserveOriginal});
        const ids = new Set(relationshipReferences(syntax));
        const retained = current.pictureFillMarkup.relationships.filter((link) => ids.has(link.id));
        picture.pictureFillMarkup = Object.freeze({syntax:freezePptxTextMarkup(syntax),
          relationships:Object.freeze([...retained, ...sources.map(source => Object.freeze({
            ...pictureReference(slide, source), id:source.relationshipId,
            type:profile.relationshipAttributes + '/image', resolvedTarget:source.partPath,
          }))])});
      }
    }
    delete picture.sourceDpi;
    delete picture.naturalSize;
    Object.assign(picture, physicalSize);
    if (!painted) delete picture.externalSource;
  }

  const nodeId = `pptx:shape:${slide.id}:${id}`;
  const parentNodeId = `pptx:slide:${slide.id}`;
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  picture = Object.freeze({ ...picture, meta: createNodeMeta({ ...current?.meta, nodeId,
    dirtyState: insertion || current?.meta?.dirtyState === 'created' ? 'created' : 'modified' }) });
  if (placement) picture = withPptxContentPlaceholder(picture, placement);
  const put = (elements: readonly PresentationDrawing[]) => placement ? putPptxContentDrawing(elements, picture, placement) : replacePicture(elements, picture);
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({ ...slide, elements: put(slide.elements), directElements: put(slide.directElements ?? slide.elements),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }) });
  const changedNodeIds = Object.freeze(insertion ? [parentNodeId, nodeId] : [nodeId]);
  const placeholder = placement?.placeholder;
  const preserved = withoutPptxPlaceholderShapeEdits(ast, slide.id, placement);
  const dirtyFields = preserved.dirtyFields ?? ast.dirtyFields;
  const event = Object.freeze({ kind: insertion ? 'insertPicture' : painted ? 'paintPicture' : 'replacePicture',
    slideId: slide.id, shapeId: id, ...optionalField('syntax', syntax), sources, ...(preserveOriginal ? { preserveOriginal } : {}), ...(placeholder ? { placeholder } : {}) });
  return Object.freeze({
    ast: Object.freeze({ ...ast, ...preserved, meta, presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      pictureAssets: Object.freeze({ ...ast.pictureAssets, ...Object.fromEntries(sources.map(source => [source.partPath, source])) }),
      resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, ...sources.map(source => source.partPath)])].sort()),
      resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, ...Object.fromEntries(sources.map(source => [source.partPath, source.mimeType])) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      dirtyFields: Object.freeze({ ...dirtyFields,
        [nodeId]: Object.freeze([...new Set([...(dirtyFields[nodeId] ?? []), 'pictureSources'])]),
      }),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, event]),
    }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze(placeholder
      ? { kind: 'property', nodeId, property: 'type', before: 'shape', after: 'image' }
      : insertion
      ? { kind: 'insert', nodeId, parentNodeId, position: slide.elements.length }
      : painted ? { kind: 'property', nodeId, ...optionalField('property', command.paint?.channel), ...optionalField('before', current?.pictureSources), ...optionalField('after', picture.pictureSources) }
        : { kind: 'property', nodeId, property: 'resourceId', ...optionalField('before', current?.resourceId), ...optionalField('after', picture.resourceId) })]),
    inverse: Object.freeze(insertion && !placeholder ? { kind: 'presentation.deleteShape', slideId: slide.id, shapeId: id }
      : { kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

function cropPictureToSlot(slot: {width:number; height:number}, image: {width:number; height:number}): Record<string, number> | undefined {
  const ratio = (slot.width / slot.height) / (image.width / image.height);
  const horizontal = Math.max(0, Math.round(50_000 * (1 - ratio)));
  const vertical = Math.max(0, Math.round(50_000 * (1 - 1 / ratio)));
  return horizontal ? { l: horizontal, r: horizontal } : vertical ? { t: vertical, b: vertical } : undefined;
}

function validateReplacement(picture: PresentationDrawing | undefined, command: PresentationEdit, ast: PresentationSnapshot, entries: OoxmlArchiveEntries) {
  if (!picture) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (picture.type !== 'image' || !picture.pictureSources) throw new TypeError(`PPTX shape is not a still image: ${command.shapeId}`);
  if (command.compressionEditData === undefined && command.sourceResource === undefined && command.sourceHash === undefined) return;
  if (picture.locks?.noSelect || picture.locks?.noCrop) throw new Error(`PPTX picture processing is locked for shape ${picture.id}`);
  const { embedded, link, vector, vectorLink, original } = picture.pictureSources;
  const source = embedded?.resourceId;
  const bytes = readPptxResourceBytes(ast, entries, source);
  const resizingPreview = original?.resourceId && ['retain', 'discard'].includes(command.compressionEditData ?? '')
    && !command.svgBase64 && command.originalResource === original.resourceId;
  if (!bytes || source !== command.sourceResource || sha256Hex(bytes) !== command.sourceHash || link || vector || vectorLink
    || (original || command.compressionEditData !== undefined) && !resizingPreview) {
    throw new Error('PPTX picture source changed or has unsupported alternate data');
  }
}

function prepareSources(ast: PresentationSnapshot, id: string, asset: PictureInput, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  const directory = posix.join(posix.dirname(ast.presentation.partPath), 'media');
  const usedParts = new Set([...ast.source.parts.map((part) => part.partPath), ...Object.keys(ast.pictureAssets ?? {})]);
  // Missing targets are reserved too. A new image must not silently repair an
  // unrelated drawing that happened to reference the same absent path.
  for (const set of ast.source.relationshipSets) for (const link of set.relationships) {
    if (link.targetMode === 'Internal') usedParts.add(link.resolvedTarget.split(/[?#]/u, 1)[0] ?? link.resolvedTarget);
  }
  // A duplicated slide can already own picture relationships staged on the
  // source slide. Reserve both original and staged IDs across the presentation.
  const usedIds = new Set(ast.source.relationshipSets.flatMap((set) => set.relationships.map((relation) => relation.id)));
  for (const source of Object.values(ast.pictureAssets ?? {})) usedIds.add(source.relationshipId);
  // One part can back multiple pictures. Keep a separate slide relationship
  // for each drawing so that retiring one source cannot detach another.
  for (const edit of ast.shapeStructureEdits) {
    if (edit.kind==='insertPicture'||edit.kind==='replacePicture'||edit.kind==='paintPicture') {
      for (const source of edit.sources) usedIds.add(source.relationshipId);
    }
  }
  const identical = (dataBase64: string,byteLength: number,mimeType: string) => {
    if (command.kind !== 'presentation.addImage') return;
    const staged = Object.values(ast.pictureAssets ?? {}).find((source) =>
      source.mimeType === mimeType && source.byteLength === byteLength && source.dataBase64 === dataBase64);
    if (staged) return staged.partPath;
    // Use the AST's type and size index before reading any matching payload.
    // Do not resolve absent relationship targets or consult external files.
    for (const part of ast.source.parts) {
      const path = part.partPath;
      if (part.contentType !== mimeType || part.bytes !== byteLength || !path.startsWith(directory+'/')) continue;
      const activeType = ast.resourceMimeTypes[path];
      let prior: Uint8Array<ArrayBufferLike> | undefined;
      if (activeType === undefined) {
        // Reimporting actual bytes can reclaim a retired source part. Its old
        // resource ID is not a read capability, and its relationship stays retired.
        if (command.imageResourceId !== undefined || ast.resourcePaths.includes(path) ||
          !ast.source.resources.some((item: Record<string, unknown>) => item.partPath === path && item.contentType === mimeType && item.bytes === byteLength)) continue;
        prior = sourceEntries?.get(path);
        if (!prior || readPptxResourceBytes(ast, sourceEntries, path) !== prior) continue;
      } else {
        if (activeType !== mimeType) continue;
        prior = readPptxResourceBytes(ast, sourceEntries, path);
      }
      if (prior && Buffer.from(prior).toString('base64') === dataBase64) return path;
    }
    return undefined;
  };
  const store = (dataBase64: string, byteLength: number, mimeType: string, extension: string, suffix: string) => {
    const partPath = identical(dataBase64,byteLength,mimeType) ?? allocatePart(usedParts, directory, 'image', '.' + extension);
    usedParts.add(partPath);
    const stem = `rIdMokrewPicture${id}${suffix}`;
    let relationshipId = stem;
    for (let index = 1; usedIds.has(relationshipId); index++) relationshipId = `${stem}_${index}`;
    usedIds.add(relationshipId);
    return Object.freeze({ partPath, relationshipId, mimeType, extension, dataBase64, byteLength });
  };
  if (!command.dataBase64) throw new TypeError('PPTX image dataBase64 is invalid');
  const embedded = store(command.dataBase64, asset.bytes.byteLength, asset.mimeType, IMAGE_FORMATS[asset.mimeType], 'Raster');
  const vector = asset.svg && command.svgBase64 ? store(command.svgBase64, asset.svg.byteLength, PPTX_SVG_MIME, 'svg', 'Vector') : undefined;
  return Object.freeze(vector ? [embedded, vector] : [embedded]);
}

function pictureReference(slide: PresentationSlide, source: PictureAsset) {
  return Object.freeze({ relationshipId: source.relationshipId, target: relativeTarget(slide.partPath, source.partPath),
    targetMode: 'Internal', resourceId: source.partPath, mimeType: source.mimeType, byteLength: source.byteLength });
}

function projectInsertedPicture(syntax: Readonly<OoxmlXmlElement>, slide: PresentationSlide, sources: readonly PictureAsset[], profile: Pick<PresentationNamespaces, 'relationshipAttributes'>) {
  const [picture] = parsePptxShapeTree({
    shapeTree: { children: [syntax] }, theme: slide.theme, addResource: part => part, pictureMarkupSource: node => node,
    entries: new Map(sources.map(source => [source.partPath, Buffer.from(source.dataBase64, 'base64')])),
    relationships: sources.map(source => ({ ...pictureReference(slide, source), id: source.relationshipId,
      type: `${profile.relationshipAttributes}/image`, resolvedTarget: source.partPath })),
    packageModel: { relationshipSets: [], contentTypes: { defaults: {}, overrides: Object.fromEntries(sources.map(source => ['/' + source.partPath, source.mimeType])) } },
  });
  if (!picture) throw new Error('Failed to project inserted PPTX picture');
  return picture;
}

function findDrawing(elements: readonly PresentationDrawing[], id: string | undefined): PresentationDrawing | undefined {
  for (const item of elements) {
    if (item.id === id) return item;
    const child = item.children && findDrawing(item.children, id);
    if (child) return child;
  }
  return undefined;
}

function replacePicture(elements: readonly PresentationDrawing[], picture: PresentationDrawing): readonly PresentationDrawing[] {
  const next = elements.map(item => {
    if (item.id === picture.id) return picture;
    if (!item.children) return item;
    const children = replacePicture(item.children, picture);
    return children === item.children ? item : Object.freeze({ ...item, children });
  });
  return next.every((item, index) => item === elements[index]) ? elements : Object.freeze(next);
}

// Fit adds transparent margins and fill crops, both in source coordinates.
// Unit focus coordinates describe the source point to center where possible.
export function pictureReplacementEdits(ast: PresentationSnapshot, { slideId, shapeId, replacementMode, focalPoint }: PresentationEdit) {
  if (!replacementMode || !['retain','fit','fill'].includes(replacementMode)) throw new Error('未知的图片替换方式。');
  if (focalPoint !== undefined && (replacementMode !== 'fill' || !focalPoint ||
      ![focalPoint.x, focalPoint.y].every(v => Number.isFinite(v) && v >= 0 && v <= 1))) {
    throw new Error('填充图片焦点应是 0 至 1 之间的源图坐标。');
  }
  if (replacementMode === 'retain') return [];
  const slide = ast.presentation.slides.find((slide: PresentationSlide) => slide.id === slideId);
  const image = slide && findDrawing(slide.elements, shapeId);
  if (!image || !slide) throw new Error('Missing PPTX image: ' + shapeId);
  const { bounds, naturalSize } = image;
  if (!naturalSize || ![bounds.width,bounds.height,naturalSize.width,naturalSize.height].every(v=>Number.isFinite(v) && v>0)) {
    throw new Error('无法确定替换图像的原始比例。');
  }
  const ref = { slideId: slide.id, shapeId: image.id };
  const edits: ({ fillMode: string; slideId: string; shapeId: string; kind: string } | { crop: {
    left: number; top: number; right: number; bottom: number }; slideId: string; shapeId: string;
    kind: string })[] = [];
  if (image.fillMode !== 'stretch') edits.push({ kind:'presentation.setImageFillMode', ...ref, fillMode:'stretch' });
  const crop = { left:0, top:0, right:0, bottom:0 };
  const aspect = (bounds.width / bounds.height) / (naturalSize.width / naturalSize.height);
  if (replacementMode === 'fit') {
    // Keep the native frame, rotation pivot, links and noChangeAspect lock.
    const margin = Math.round((1 - Math.max(aspect,1/aspect))*50000)/1000;
    if (aspect < 1) crop.top = crop.bottom = margin;
    else crop.left = crop.right = margin;
  } else {
    const visible = Math.min(aspect,1/aspect);
    const axis = aspect < 1 ? 'x' : 'y';
    const offset = Math.min(1 - visible, Math.max(0,(focalPoint?.[axis] ?? .5) - visible / 2));
    const leading = Math.round(offset * 100000);
    const trailing = Math.round((1-visible)*100000) - leading;
    crop[axis === 'x' ? 'left' : 'top'] = leading/1000;
    crop[axis === 'x' ? 'right' : 'bottom'] = trailing/1000;
  }
  edits.push({kind:'presentation.setImageCrop', ...ref, crop});
  return edits;
}
