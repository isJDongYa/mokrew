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
const PNG = 'image/png';
const JPEG = 'image/jpeg';
const maxAxis = 4096;


function animatedPng(bytes: Uint8Array): boolean {
  const view = new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
  for (let offset = 8; offset + 12 <= bytes.length;) {
    const length = view.getUint32(offset);
    if (length + 12 > bytes.length - offset) break;
    const type = view.getUint32(offset + 4);
    if (type === 0x6163544c) return true;
    if (type === 0x49444154) break;
    offset += length + 12;
  }
  return false;
}

export async function pictureBitmap(bytes: Uint8Array<ArrayBuffer>, mime: string): Promise<ImageBitmap> {
  if (mime !== JPEG && (mime !== PNG || animatedPng(bytes))) {
    throw new Error('Processing requires a static embedded PNG or JPEG picture');
  }
  const image = await createImageBitmap(new Blob([bytes],{ type:mime }));
  if (image.width <= maxAxis && image.height <= maxAxis) return image;
  image.close();
  throw new Error('Picture processing supports dimensions up to 4096 by 4096 pixels');
}

export function pictureSurface(width: number, height: number) {
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d');
  if (!context) throw new Error('Picture canvas unavailable');
  return context;
}

export function encodedPicture(context: CanvasRenderingContext2D) {
  const prefix = 'data:' + PNG + ';base64,';
  const url = context.canvas.toDataURL(PNG);
  if (!url.startsWith(prefix)) throw new Error('Could not encode the picture as PNG');
  return { mimeType:PNG, dataBase64:url.slice(prefix.length) };
}
