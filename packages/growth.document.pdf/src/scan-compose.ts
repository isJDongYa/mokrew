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
import { type PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { scanPageLayout } from '@mokrew/contracts/scan-layout';
import type { ScanImage, ScanPdfEngine, ScanPdfOptions } from '@mokrew/contracts/document-engine';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import { compilePdfDocumentAst, createAuthoredPdfAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';
import { addPdfImageObjects, jpegDimensions, readPdfImportedImage } from './engine/pdfRuntime/editing/pdfImageReplacement.js';
import { pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Drawing = Awaited<ReturnType<CanvasEnvironment['context']>>;
type DecodedImage = Awaited<ReturnType<Drawing['loadImage']>>;
type ScanMetadata = { orientation: number; colorManaged: boolean };
type ScanFormat = ScanMetadata & { mime: 'image/png' | 'image/jpeg' | 'image/webp'; width: number; height: number; components?: number };
type PdfObject = { ref: ReturnType<typeof pdfRef>; value: ReturnType<typeof pdfDict> | ReturnType<typeof pdfStream> };

const pngSignature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
const maxPixels = 32_000_000;
const maxImageBytes = 32 * 1024 * 1024;
const maxPdfBytes = 100 * 1024 * 1024;

function exifOrientation(tiff: Buffer): number {
  const order = tiff.toString('ascii', 0, 2);
  if (tiff.length < 8 || order !== 'II' && order !== 'MM') return 1;
  const little = order === 'II';
  const u16 = (offset: number) => little ? tiff.readUInt16LE(offset) : tiff.readUInt16BE(offset);
  const u32 = (offset: number) => little ? tiff.readUInt32LE(offset) : tiff.readUInt32BE(offset);
  const directory = u32(4);
  if (u16(2) !== 42 || directory < 8 || directory > tiff.length - 2) return 1;
  const count = Math.min(u16(directory), Math.floor((tiff.length - directory - 2) / 12));
  for (let index = 0; index < count; index++) {
    const offset = directory + 2 + index * 12;
    if (u16(offset) !== 0x0112 || u16(offset + 2) !== 3 || u32(offset + 4) !== 1) continue;
    const orientation = u16(offset + 8);
    return orientation >= 1 && orientation <= 8 ? orientation : 1;
  }
  return 1;
}

function jpegMetadata(data: Buffer): ScanMetadata {
  const metadata = { orientation: 1, colorManaged: false };
  let offset = 2;
  while (offset + 4 < data.length && data[offset] === 0xff) {
    while (data[offset] === 0xff) offset++;
    const marker = data[offset++];
    if (marker === 0xda || marker === 0xd9 || offset + 2 > data.length) break;
    if (marker === 1 || marker !== undefined && marker >= 0xd0 && marker <= 0xd7) continue;
    const length = data.readUInt16BE(offset);
    if (length < 2 || offset + length > data.length) break;
    if (marker === 0xe1 && length >= 16 && data.toString('latin1', offset + 2, offset + 8) === 'Exif\0\0') {
      metadata.orientation = exifOrientation(data.subarray(offset + 8, offset + length));
    }
    if (marker === 0xe2 && length >= 16 && data.toString('latin1', offset + 2, offset + 14) === 'ICC_PROFILE\0') metadata.colorManaged = true;
    offset += length;
  }
  return metadata;
}

function pngMetadata(data: Buffer): ScanMetadata {
  const metadata = { orientation: 1, colorManaged: false };
  let offset = 8;
  while (offset + 12 <= data.length) {
    const size = data.readUInt32BE(offset);
    const type = data.toString('ascii', offset + 4, offset + 8);
    const end = offset + 8 + size;
    if (end + 4 > data.length || type === 'IEND') break;
    if (type === 'eXIf') metadata.orientation = exifOrientation(data.subarray(offset + 8, end));
    if (type === 'iCCP' || type === 'gAMA' || type === 'cHRM' || type === 'cICP') metadata.colorManaged = true;
    offset = end + 4;
  }
  return metadata;
}

function webpGeometry(data: Buffer): { width: number; height: number } {
  const end = data.readUInt32LE(4) + 8;
  if (end > data.length) throw new TypeError('Truncated WebP image');
  let offset = 12;
  while (offset + 8 <= end) {
    const tag = data.toString('ascii', offset, offset + 4), size = data.readUInt32LE(offset + 4);
    const start = offset + 8;
    if (start + size > end) break;
    if (size >= 10 && tag === 'VP8X') {
      if (itemAt(data, start) & 2) throw new TypeError('Choose a still image instead of an animated WebP');
      return { width: data.readUIntLE(start + 4, 3) + 1, height: data.readUIntLE(start + 7, 3) + 1 };
    }
    if (size >= 10 && tag === 'VP8 ' && data.subarray(start + 3, start + 6).equals(Buffer.from([0x9d, 0x01, 0x2a]))) {
      return { width: data.readUInt16LE(start + 6) & 0x3fff, height: data.readUInt16LE(start + 8) & 0x3fff };
    }
    if (size >= 5 && tag === 'VP8L' && data[start] === 0x2f) {
      const dimensions = data.readUInt32LE(start + 1);
      return { width: (dimensions & 0x3fff) + 1, height: ((dimensions >>> 14) & 0x3fff) + 1 };
    }
    offset = start + size + (size & 1);
  }
  throw new TypeError('WebP image dimensions are unavailable');
}

function scanFormat(data: Buffer): ScanFormat {
  if (data.length < 12 || data.length > maxImageBytes) throw new RangeError('A scan image must be at most 32 MiB');
  let format: ScanFormat;
  if (data[0] === 0xff && data[1] === 0xd8) {
    format = { mime: 'image/jpeg', ...jpegDimensions(data), ...jpegMetadata(data) };
  } else if (data.length >= 33 && data.subarray(0, 8).equals(pngSignature) && data.toString('ascii', 12, 16) === 'IHDR') {
    format = { mime: 'image/png', width: data.readUInt32BE(16), height: data.readUInt32BE(20), ...pngMetadata(data) };
  } else if (data.toString('ascii', 0, 4) === 'RIFF' && data.toString('ascii', 8, 12) === 'WEBP') {
    format = { mime: 'image/webp', ...webpGeometry(data), orientation: 1, colorManaged: true };
  } else throw new TypeError('Choose PNG, JPEG, or static WebP scan images');
  if (!format.width || !format.height || format.width * format.height > maxPixels) {
    throw new RangeError('A scan image must be at most 32 million pixels');
  }
  return format;
}

function orientPng(image: DecodedImage, drawing: Drawing, orientation: number) {
  const { width: w, height: h } = image;
  if (orientation === 1) return image;
  const transforms: Record<number, [number, number, number, number, number, number]> = {
    2: [-1, 0, 0, 1, w, 0], 3: [-1, 0, 0, -1, w, h], 4: [1, 0, 0, -1, 0, h],
    5: [0, 1, 1, 0, 0, 0], 6: [0, 1, -1, 0, h, 0], 7: [0, -1, -1, 0, h, w], 8: [0, -1, 1, 0, 0, w],
  };
  const surface = drawing.createCanvas(orientation >= 5 ? h : w, orientation >= 5 ? w : h);
  const context = surface.getContext('2d');
  const transform = transforms[orientation];
  if (!transform) return image;
  context.setTransform(...transform);
  context.drawImage(image, 0, 0);
  return surface;
}

async function loadSource(source: ScanImage, drawing: Drawing, signal: AbortSignal) {
  const data = Buffer.from(source.bytes.buffer, source.bytes.byteOffset, source.bytes.byteLength);
  try {
    const format = scanFormat(data);
    signal.throwIfAborted();
    const decoded = await drawing.loadImage(data);
    signal.throwIfAborted();
    const image = format.mime === 'image/png' ? orientPng(decoded, drawing, format.orientation) : decoded;
    if (!image.width || !image.height || image.width * image.height > maxPixels) throw new RangeError('Unsupported scan dimensions');
    return { data, format, image };
  } catch (error) {
    signal.throwIfAborted();
    throw new Error(source.name + ' · ' + (error instanceof Error ? error.message : String(error)));
  }
}

function pngSnapshot(image: ReturnType<typeof orientPng>, drawing: Drawing, width: number, height: number) {
  const canvas = drawing.createCanvas(width, height);
  canvas.getContext('2d').drawImage(image, 0, 0, width, height);
  return canvas.toBuffer('image/png');
}

function pdfImage({ data, format, image }: Awaited<ReturnType<typeof loadSource>>, drawing: Drawing) {
  if (format.mime === 'image/jpeg' && format.orientation === 1 && !format.colorManaged && format.components !== 4) {
    return readPdfImportedImage(data, format.mime);
  }
  if (format.mime === 'image/png' && format.orientation === 1 && !format.colorManaged && data[24] === 8 && data[28] === 0
    && image.width === format.width && image.height === format.height) {
    return readPdfImportedImage(data, format.mime);
  }
  return readPdfImportedImage(pngSnapshot(image, drawing, image.width, image.height), 'image/png');
}

const pdfNumber = (value: number) => String(Number(value.toFixed(6)));

export function scanComposer(canvas: CanvasEnvironment): ScanPdfEngine {
  return {
    async inspectScanImage(source, signal) {
      const drawing = await canvas.context();
      const { image } = await loadSource(source, drawing, signal);
      const scale = Math.min(1, 250 / Math.max(image.width, image.height));
      const preview = pngSnapshot(image, drawing, Math.max(1, Math.round(image.width * scale)), Math.max(1, Math.round(image.height * scale)));
      return { width: image.width, height: image.height, thumbnail: preview.toString('base64') };
    },
    async composeScanPdf(sources, name, options, signal) {
      const ast = await createScanPdfAst(canvas, sources, name, options, signal);
      signal.throwIfAborted();
      return compilePdfDocumentAst(ast);
    },
  };
}

export async function createScanPdfAst(
  canvas: CanvasEnvironment, sources: (ScanImage & {paper?:{width:number;height:number}})[], name: string, options: ScanPdfOptions, signal: AbortSignal,
) {
  signal.throwIfAborted();
  if (!sources.length || sources.length > 64) throw new RangeError('Choose 1–64 scan images');
  const drawing = await canvas.context();
  const root = pdfRef(1), pages = pdfRef(2), info = pdfRef(3);
  const contents = pdfDict({ Title: name.replace(/\.pdf$/iu, ''), Producer: 'mokrew' });
  const objects: PdfObject[] = [
    { ref: root, value: pdfDict({ Type: pdfName('Catalog'), Pages: pages }) },
    { ref: pages, value: pdfDict({ Type: pdfName('Pages'), Count: sources.length, Kids: [] }) },
    { ref: info, value: contents },
  ];
  let lastNumber = objects.length;
  let pdfBytes = 0;
  const nextRef = () => pdfRef(++lastNumber);
  const addObject = (ref: PdfObject['ref'], value: PdfObject['value']) => {
    pdfBytes += 'data' in value && Buffer.isBuffer(value.data) ? value.data.byteLength : 0;
    if (pdfBytes > maxPdfBytes) throw new RangeError('The resulting scan PDF exceeds 100 MiB');
    objects.push({ ref, value });
  };
  const children: PdfRefValue[] = [];
  for (const source of sources) {
    const input = await loadSource(source, drawing, signal);
    const image = pdfImage(input, drawing);
    // A print projection already has a physical page size. Raster density
    // must not change sheet margins, slide aspect ratio or Word pagination.
    const paper=source.paper;
    if(paper && Math.abs(image.width*paper.height-image.height*paper.width)>paper.width+paper.height)
      throw new Error('打印图像和纸张宽高比不一致。');
    const { paperWidth, paperHeight, drawnWidth, drawnHeight, x, y } = paper ?
      {paperWidth:paper.width,paperHeight:paper.height,drawnWidth:paper.width,drawnHeight:paper.height,x:0,y:0} :
      scanPageLayout(image, options);
    if (Math.max(paperWidth, paperHeight) > 14400) throw new RangeError('Choose a higher DPI or standard paper size');
    const bitmap = addPdfImageObjects(image, nextRef, addObject);
    const stream = nextRef();
    const values = [drawnWidth, 0, 0, drawnHeight, x, y].map(pdfNumber).join(' ');
    addObject(stream, pdfStream(Buffer.from('q\n' + values + ' cm\n/ScanImage Do\nQ\n', 'ascii')));
    const page = nextRef();
    children.push(page);
    addObject(page, pdfDict({
      Type: pdfName('Page'), Parent: pages, MediaBox: [0, 0, paperWidth, paperHeight],
      Resources: pdfDict({ XObject: pdfDict({ ScanImage: bitmap }) }), Contents: stream,
    }));
  }
  objects[1] = { ref: pages, value: pdfDict({ Type: pdfName('Pages'), Count: children.length, Kids: children }) };
  signal.throwIfAborted();
  return createAuthoredPdfAst(objects, root, info);
}
