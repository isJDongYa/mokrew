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
import { pictureDevice } from '../pictureDevice.js';
import type { Image, SKRSContext2D } from '@napi-rs/canvas';
import { PPTX_PICTURE_MAXIMUM_AXIS } from '../ast/pictureBatch.js';
import type { PictureRasterMime } from '../ast/pictureBatch.js';
import { pptxPictureMeasurements } from './pictureResources.js';

const maxAxis = PPTX_PICTURE_MAXIMUM_AXIS;

export function decodePptxStaticPicture(bytes: Uint8Array, mime: string): Image {
  const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const size = pptxPictureMeasurements(data, mime);
  if (!size || (mime !== 'image/jpeg' && (mime !== 'image/png' || animatedPng(data)))) {
    throw new Error('Processing requires a static embedded PNG or JPEG picture');
  }
  if (size.width > maxAxis || size.height > maxAxis) throw new Error('Picture processing supports dimensions up to 4096 by 4096 pixels');
  const { Image } = pictureDevice();
  const image = new Image();
  image.src = data;
  if (!image.complete || !image.width || !image.height) throw new Error('PPTX picture could not be decoded');
  return image;
}

export function pptxPictureCanvas(width: number, height: number) {
  const { createCanvas } = pictureDevice();
  return createCanvas(width, height).getContext('2d');
}

export function encodePptxPicture(context: SKRSContext2D, mime: PictureRasterMime, quality = 94): Buffer {
  if (mime === 'image/png') return context.canvas.encodeSync('png');
  return context.canvas.encodeSync(mime === 'image/jpeg' ? 'jpeg' : 'webp', quality);
}

function animatedPng(bytes: Buffer): boolean {
  for (let offset = 8; offset + 12 <= bytes.length;) {
    const length = bytes.readUInt32BE(offset);
    if (length + 12 > bytes.length - offset) break;
    const type = bytes.readUInt32BE(offset + 4);
    if (type === 0x6163544c) return true;
    if (type === 0x49444154) break;
    offset += length + 12;
  }
  return false;
}
