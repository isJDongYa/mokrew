import { sha256Hex } from '@mokrew/document/metadata/sha256';
import type { Image, SKRSContext2D } from '@napi-rs/canvas';
import {
  PPTX_PICTURE_MAXIMUM_AXIS, PPTX_PICTURE_MAXIMUM_PIXELS, PPTX_PICTURE_PAYLOAD_LIMIT,
  pptxSelectedPictureSource, resolvePptxPictureSelection,
} from '../ast/pictureBatch.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { decodePptxStaticPicture, encodePptxPicture, pptxPictureCanvas } from '../presentation/pictureRaster.js';
import { pptxPictureMeasurements } from '../presentation/pictureResources.js';

type RewriteMode = 'deskew' | 'watermark' | 'compress';
type Snapshot = Parameters<typeof resolvePptxPictureSelection>[0] & Parameters<typeof readPptxResourceBytes>[0] & {
  readonly presentation: { readonly slideSize?: { readonly width: number; readonly height: number } };
};
type Command = Readonly<Record<string, unknown>> & { readonly slideId: unknown; readonly shapeIds: unknown };

export function planPptxPictureBatch(ast: Snapshot, sourceEntries: ReadonlyMap<string, Uint8Array>, command: Command) {
  const { mode, slideId } = command;
  const pictures = resolvePptxPictureSelection(ast, command, mode === 'rotate' ? 1000 : undefined);
  if (mode === 'rotate') {
    const degrees = finite(command.degrees, -Infinity, Infinity, 'picture rotation');
    if (pictures.length < 2 || degrees % 360 === 0) throw new RangeError('Select two or more pictures and enter a nonzero rotation');
    for (const picture of pictures) {
      if (picture.locks?.noSelect || picture.locks?.noRot) throw new Error('PPTX picture rotation is locked: ' + picture.id);
    }
    return pictures.map(({ id, bounds, rotation }) => ({
      kind: 'presentation.setShapeTransform', slideId, shapeId: id, bounds,
      rotation: ((((rotation ?? 0) + degrees) % 360) + 360) % 360,
    }));
  }
  if (mode !== 'stitch' && mode !== 'deskew' && mode !== 'watermark' && mode !== 'compress') {
    throw new TypeError('Unsupported PPTX picture batch mode');
  }
  let availablePixels = PPTX_PICTURE_MAXIMUM_PIXELS;
  const sources = pictures.map(picture => {
    const relationships = picture.pictureSources;
    if (picture.locks?.noSelect || mode !== 'stitch' && (picture.locks?.noCrop
      || relationships?.link || relationships?.vectorLink || relationships?.original)) {
      throw new Error('PPTX picture processing is locked or has alternate data: ' + picture.id);
    }
    const { part, mime } = pptxSelectedPictureSource(picture);
    const bytes = readPptxResourceBytes(ast, sourceEntries, part);
    if (!bytes) throw new Error('PPTX picture source is missing: ' + part);
    if (mode === 'stitch') {
      const size = pptxPictureMeasurements(bytes, mime);
      availablePixels -= (size?.width ?? 0) * (size?.height ?? 0);
      if (availablePixels < 0) throw new RangeError('The selected picture sources are too large to combine together');
    }
    return { picture, part, mime, bytes };
  });
  if (mode === 'stitch') {
    const name = validText(command.name, 120, 'stitched picture name');
    const horizontal = command.direction === 'horizontal';
    if (sources.length < 2 || !horizontal && command.direction !== 'vertical') {
      throw new TypeError('Select at least two pictures and a stitch direction');
    }
    const images = sources.map(({ bytes, mime }) => decodePptxStaticPicture(bytes, mime));
    const result = combinePictures(images, horizontal);
    return [{
      kind: 'presentation.addImage', slideId, name, fitImage: true,
      bounds: command.bounds ?? initialSlot(ast.presentation.slideSize),
      alt: pictures.map(picture => picture.name).filter(Boolean).join(' / ').slice(0, 512),
      mimeType: 'image/png', dataBase64: encodePptxPicture(result, 'image/png').toString('base64'),
    }];
  }
  const settings = rewriteSettings(mode, command);
  let availableBytes = PPTX_PICTURE_PAYLOAD_LIMIT;
  const edits = sources.flatMap(({ picture, part, mime, bytes }) => {
    const image = decodePptxStaticPicture(bytes, mime);
    const surface = rewritePicture(image, settings);
    const mimeType = settings.mode === 'compress' && mime === 'image/jpeg' ? 'image/jpeg' : 'image/png';
    const changed = encodePptxPicture(surface, mimeType, settings.mode === 'compress' ? settings.quality : undefined);
    if (settings.mode === 'compress' && changed.byteLength >= bytes.byteLength) return [];
    const dataBase64 = changed.toString('base64');
    availableBytes -= dataBase64.length;
    if (availableBytes < 0) throw new RangeError('The batch exceeds the supported picture edit size');
    return [{
      kind: 'presentation.replaceImage', slideId, shapeId: picture.id, sourceResource: part,
      sourceHash: sha256Hex(bytes), mimeType, dataBase64,
    }];
  });
  if (!edits.length) throw new Error('These settings did not reduce any of the selected pictures');
  return edits;
}

function rewriteSettings(mode: RewriteMode, input: Command) {
  if (mode === 'deskew') {
    const degrees = finite(input.degrees, -20, 20, 'tilt correction');
    if (degrees === 0) throw new RangeError('Enter a nonzero tilt correction');
    return { mode, degrees };
  }
  if (mode === 'watermark') {
    return { mode, text: validText(input.text, 100, 'watermark'), opacity: finite(input.opacity, 10, 100, 'watermark opacity') };
  }
  const maxDimension = finite(input.maxDimension, 64, PPTX_PICTURE_MAXIMUM_AXIS, 'maximum picture dimension');
  if (!Number.isInteger(maxDimension)) throw new TypeError('Maximum picture dimension must be an integer');
  return { mode, maxDimension, quality: finite(input.quality, 10, 100, 'JPEG quality') };
}

function rewritePicture(image: Image, settings: ReturnType<typeof rewriteSettings>) {
  const { width, height } = image;
  const scale = settings.mode === 'compress' ? Math.min(1, settings.maxDimension / Math.max(width, height)) : 1;
  const canvas = pptxPictureCanvas(Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale)));
  if (settings.mode !== 'deskew') {
    canvas.imageSmoothingQuality = 'high';
    canvas.drawImage(image, 0, 0, canvas.canvas.width, canvas.canvas.height);
    if (settings.mode === 'watermark') paintWatermark(canvas, width, height, settings.text, settings.opacity / 100);
    return canvas;
  }
  const angle = settings.degrees * Math.PI / 180;
  const projectedWidth = width * Math.cos(angle) + height * Math.abs(Math.sin(angle));
  const projectedHeight = height * Math.cos(angle) + width * Math.abs(Math.sin(angle));
  const fit = Math.min(width / projectedWidth, height / projectedHeight);
  canvas.translate(width / 2, height / 2);
  canvas.rotate(angle);
  canvas.scale(fit, fit);
  canvas.drawImage(image, -width / 2, -height / 2);
  return canvas;
}

function paintWatermark(context: SKRSContext2D, width: number, height: number, text: string, opacity: number) {
  const size = Math.max(6, Math.round(Math.min(width, height) * .10));
  const padding = Math.max(2, Math.round(size * .46));
  const margin = Math.max(1, Math.round(Math.min(width, height) * .045));
  const available = Math.max(1, width - 2 * margin - 2 * padding);
  context.font = `bold ${size}px sans-serif`;
  context.textBaseline = 'middle';
  const measured = Math.min(context.measureText(text).width, available);
  const start = width - margin - measured - 2 * padding;
  const top = height - margin - size - 2 * padding;
  context.globalAlpha = opacity;
  context.fillStyle = '#14252d';
  context.fillRect(start, top, measured + 2 * padding, size + 2 * padding);
  context.fillStyle = '#ffffff';
  context.fillText(text, start + padding, top + padding + size * .5, available);
}

function combinePictures(images: readonly Image[], horizontal: boolean) {
  const common = Math.min(...images.map(image => horizontal ? image.height : image.width));
  const lengths = images.map(image => common * (horizontal ? image.width / image.height : image.height / image.width));
  const total = lengths.reduce((sum, length) => sum + length, 0);
  const maxAxis = PPTX_PICTURE_MAXIMUM_AXIS;
  const scale = Math.min(1, (maxAxis - images.length) / total, maxAxis / common);
  const widths = lengths.map(length => Math.max(1, Math.floor(length * scale)));
  const length = widths.reduce((sum, value) => sum + value, 0);
  const across = Math.max(1, Math.floor(common * scale));
  const canvas = pptxPictureCanvas(horizontal ? length : across, horizontal ? across : length);
  let offset = 0;
  for (const [index, image] of images.entries()) {
    const span = widths[index]!;
    if (horizontal) canvas.drawImage(image, offset, 0, span, across);
    else canvas.drawImage(image, 0, offset, across, span);
    offset += span;
  }
  return canvas;
}

function initialSlot(size = { width: 12_192_000, height: 6_858_000 }) {
  return {
    x: Math.round(size.width * .15), y: Math.round(size.height * .18),
    width: Math.round(size.width * .62), height: Math.round(size.height * .38),
  };
}

function validText(value: unknown, limit: number, field: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > limit || /[\x00-\x1f]/u.test(value)) {
    throw new TypeError('Invalid PPTX ' + field);
  }
  return value.trim();
}

function finite(value: unknown, min: number, max: number, field: string) {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max) throw new RangeError('Invalid PPTX ' + field);
  return value;
}
