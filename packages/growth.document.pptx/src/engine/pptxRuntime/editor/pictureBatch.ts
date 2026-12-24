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
import { pictureLayout, pictureStitchPlan } from '@mokrew/pptx-shared/pptx-picture-effects';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import type { Image } from '@napi-rs/canvas';
import {
  PPTX_PICTURE_MAXIMUM_PIXELS, PPTX_PICTURE_PAYLOAD_LIMIT,
  pptxSelectedPictureSource, resolvePptxPictureSelection,
} from '../ast/pictureBatch.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { decodePptxStaticPicture, encodePptxPicture, pptxPictureCanvas } from '../presentation/pictureRaster.js';
import { pptxPictureMeasurements } from '../presentation/pictureResources.js';

import { pictureRewrite, validText, finite } from '../presentation/pictureRewrite.js';

type Snapshot = Parameters<typeof resolvePptxPictureSelection>[0] & Parameters<typeof readPptxResourceBytes>[0] & {
  readonly presentation: { readonly slideSize?: { readonly width: number; readonly height: number } };
};
type Command = Pick<import('../presentationTypes.js').PresentationEdit,
  'mode' | 'columns' | 'gap' | 'degrees' | 'name' | 'direction' | 'quality' | 'bounds'> & {
  readonly slideId: string | undefined;
  readonly shapeIds: readonly string[] | undefined;
};

export function planPptxPictureBatch(ast: Snapshot, sourceEntries: ReadonlyMap<string, Uint8Array>, command: Command) {
  const { mode, slideId } = command;
  if (typeof slideId !== 'string') throw new TypeError('PPTX picture selection requires a slide ID');
  const pictures = resolvePptxPictureSelection(ast, command, mode === 'rotate' ? 1000 : undefined);
  if (mode === 'layout') {
    const page = ast.presentation.slides.find(slide => slide.id === slideId);
    if (!page || !ast.presentation.slideSize || pictures.some(item => !page.elements.includes(item) || item.locks?.noSelect
      || item.locks?.noMove || item.locks?.noResize)) throw new Error('Select unlocked pictures outside groups');
    const layout = pictureLayout(ast.presentation.slideSize, pictures, finite(command.columns, 1, pictures.length, 'columns'),
      finite(command.gap, 0, 10, 'spacing'));
    return pictures.map(({ id }, i) => ({ kind: 'presentation.setShapeTransform', slideId, shapeId: id, bounds: itemAt(layout, i) }));
  }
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
  if (mode !== 'turn' && mode !== 'crop' && mode !== 'sharpen' && mode !== 'stamp' && mode !== 'background' && mode !== 'resize'
    && mode !== 'stitch' && mode !== 'deskew' && mode !== 'watermark' && mode !== 'compress') {
    throw new TypeError('Unsupported PPTX picture batch mode');
  }
  let availablePixels = PPTX_PICTURE_MAXIMUM_PIXELS;
  const sources = pictures.map(picture => {
    const relationships = picture.pictureSources;
    if (picture.locks?.noSelect || mode === 'turn' && picture.locks?.noRot || mode !== 'stitch' && (picture.locks?.noCrop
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
  const rewrite = pictureRewrite({ ...command, mode });
  let availableBytes = PPTX_PICTURE_PAYLOAD_LIMIT;
  const edits = sources.flatMap(({ picture, part, mime, bytes }) => {
    const image = decodePptxStaticPicture(bytes, mime);
    const { surface, unchanged } = rewrite(image);
    if (unchanged) return [];
    const mimeType = mode === 'compress' && mime === 'image/jpeg' ? 'image/jpeg' : 'image/png';
    const changed = encodePptxPicture(surface, mimeType, mode === 'compress' ? Number(command.quality) : undefined);
    if (mode === 'compress' && changed.byteLength >= bytes.byteLength) return [];
    const dataBase64 = changed.toString('base64');
    availableBytes -= dataBase64.length;
    if (availableBytes < 0) throw new RangeError('The batch exceeds the supported picture edit size');
    return [{
      kind: 'presentation.replaceImage', slideId, shapeId: picture.id, sourceResource: part,
      sourceHash: sha256Hex(bytes), mimeType, dataBase64,
    }];
  });
  if (!edits.length) throw new Error(mode === 'deskew' ? 'No reliable tilt detected. Try a manual angle.'
    : 'These settings did not reduce any of the selected pictures');
  return edits;
}

function combinePictures(images: readonly Image[], horizontal: boolean) {
  const { width, height, boxes } = pictureStitchPlan(images, horizontal);
  const canvas = pptxPictureCanvas(width, height);
  for (const [index, box] of boxes.entries()) {
    canvas.drawImage(itemAt(images, index), box.x, box.y, box.width, box.height);
  }
  return canvas;
}

function initialSlot(size = { width: 12_192_000, height: 6_858_000 }) {
  return {
    x: Math.round(size.width * .15), y: Math.round(size.height * .18),
    width: Math.round(size.width * .62), height: Math.round(size.height * .38),
  };
}
