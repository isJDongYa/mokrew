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
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { preparePptxPictureInput } from '../ast/pictureCreation.js';
import { PPTX_SVG_MIME, pptxPictureMeasurements } from '../presentation/pictureResources.js';
import { paintPptxSvg } from '../presentation/svgPaint.js';
import { stagePptxAstPaintedPicture } from './pictureSources.js';

type IconShape = {
  readonly id: string;
  readonly type: string;
  readonly locks?: { readonly noSelect?: boolean };
  readonly pictureSources?: { readonly vector?: { readonly resourceId?: string; readonly mimeType?: string; readonly targetMode?: string } };
  readonly children?: readonly IconShape[];
};
type IconSnapshot = {
  readonly presentation: { readonly slides: readonly { readonly id: string; readonly elements: readonly IconShape[] }[] };
  readonly pictureAssets?: Readonly<Record<string, { readonly dataBase64: string }>>;
};
type IconPaintSelector = {
  slideId: string;
  shapeId: string;
  resourceId?: string;
  sourceHash: unknown;
  paint: unknown;
  targets: unknown;
};
type IconPaintCommand = IconPaintSelector & { kind: 'presentation.setSvgPaint'; paintedHash: unknown; mimeType: unknown; dataBase64: unknown };
type SourceEntries = ReadonlyMap<string, Uint8Array>;

export function previewPptxSvgPaint(ast: IconSnapshot, sourceEntries: SourceEntries, selector: IconPaintSelector) {
  const { bytes, hash } = preparePptxSvgPaint(ast, sourceEntries, selector);
  return { svgBase64: bytes.toString('base64'), hash };
}

export function editPptxAstIconPaint(ast: import('../presentationTypes.js').PresentationSnapshot, command: IconPaintCommand, sourceEntries: SourceEntries) {
  const { original, bytes, hash } = preparePptxSvgPaint(ast, sourceEntries, command);
  if (hash !== command.paintedHash) throw new Error('PPTX fallback does not match the prepared SVG paint');
  if (Buffer.from(original).equals(bytes)) return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
  if (typeof command.dataBase64 !== 'string' || command.mimeType !== 'image/png') throw new TypeError('PPTX SVG paint requires a PNG fallback');
  const svgBase64 = bytes.toString('base64');
  const asset = preparePptxPictureInput({ mimeType: command.mimeType, dataBase64: command.dataBase64, svgBase64 });
  const { width, height } = asset.dimensions;
  const raster = pptxPictureMeasurements(asset.bytes, command.mimeType);
  if (!raster) throw new TypeError('PPTX icon has no raster fallback');
  const { width: rasterWidth, height: rasterHeight } = raster;
  if (rasterWidth > 2048 || rasterHeight > 2048) throw new RangeError('PPTX SVG compatibility image exceeds the supported size');
  const scale = Math.min(rasterWidth / width, rasterHeight / height);
  if (Math.abs(rasterWidth - width * scale) > 2 || Math.abs(rasterHeight - height * scale) > 2) {
    throw new RangeError('PPTX SVG compatibility image does not match the vector aspect ratio');
  }
  if (typeof command.sourceHash !== 'string' || !command.paint || typeof command.paint !== 'object'
      || !('channel' in command.paint) || typeof command.paint.channel !== 'string') throw new TypeError('Invalid PPTX SVG paint channel');
  const {slideId, shapeId, kind, sourceHash, dataBase64, mimeType} = command;
  return stagePptxAstPaintedPicture(ast, {
    slideId, shapeId, kind, sourceHash, dataBase64, mimeType, svgBase64, paint: {channel:command.paint.channel},
  }, sourceEntries, asset);
}

function preparePptxSvgPaint(ast: IconSnapshot, sourceEntries: SourceEntries, selector: IconPaintSelector) {
  const slide = ast.presentation.slides.find(({ id }) => id === selector.slideId);
  if (!slide) throw new Error(`PPTX slide was not found: ${selector.slideId}`);
  const shape = findIcon(slide.elements, selector.shapeId);
  if (!shape) throw new Error(`PPTX shape was not found: ${selector.shapeId}`);
  if (shape.type !== 'image') throw new TypeError(`PPTX shape is not a still image: ${selector.shapeId}`);
  if (shape.locks?.noSelect) throw new Error(`PPTX graphic paint is locked for shape ${selector.shapeId} (noSelect)`);
  const vector = shape.pictureSources?.vector;
  const resourceId = vector?.resourceId;
  if (!resourceId || resourceId !== selector.resourceId || vector.targetMode !== 'Internal' || vector.mimeType !== PPTX_SVG_MIME) {
    throw new Error('PPTX graphic must reference the current embedded SVG');
  }
  const original = readPptxResourceBytes(ast, sourceEntries, resourceId);
  if (!original) throw new Error('PPTX graphic SVG bytes are missing');
  const bytes = paintPptxSvg(original, selector);
  return { original, bytes, hash: sha256Hex(bytes) };
}

function findIcon(elements: readonly IconShape[], id: string): IconShape | undefined {
  for (const element of elements) {
    if (element.id === id) return element;
    const nested = element.children && findIcon(element.children, id);
    if (nested) return nested;
  }
  return undefined;
}
