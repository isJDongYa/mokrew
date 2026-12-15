import type { Fields } from './office-ribbon.js';
import { slidePictureResources } from './slide-picture-resources.js';

export type PictureBatchSettings = { mode: 'rotate' | 'deskew'; degrees: number }
  | { mode: 'watermark'; text: string; opacity: number }
  | { mode: 'stitch'; direction: 'horizontal' | 'vertical'; name: string }
  | { mode: 'compress'; maxDimension: number; quality: number };
export type PictureExportSettings = { local?: boolean; format: string; names: string; prefix: string; start?: number; interval?: number };

const PNG = 'image/png';
const JPEG = 'image/jpeg';
const maxAxis = 4096;
const maxItems = 16;
const rasterExtensions = /\.(?:png|jpe?g)$/iu;

export function canExportPictures(shapes: readonly Fields[]): boolean {
  return shapes.length > 0 && shapes.length <= maxItems && shapes.every(shape => shape.type === 'image'
    && Boolean(slidePictureResources(shape).resource));
}

export function canProcessPictures(shapes: readonly Fields[]): boolean {
  return canExportPictures(shapes) && shapes.every(shape => rasterExtensions.test(slidePictureResources(shape).resource));
}

export const decodePictureData = (base64: string) => Uint8Array.from(atob(base64), character => character.charCodeAt(0));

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
