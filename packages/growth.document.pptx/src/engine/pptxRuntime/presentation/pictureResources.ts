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
import { optionalField, omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

export const PPTX_SVG_EXTENSION_URI = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
export const PPTX_PHOTO_EXTENSION_URI = '{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}';
export const PPTX_SVG_MIME = 'image/svg+xml';

type Element = { name: { localName: string; namespaceUri: string } };

export function pictureExtension(blip: Element, key: 'svg' | 'photo' | 'dpi') {
  const a = blip.name.namespaceUri;
  const list = childOoxmlElements(blip, a, 'extLst')[0];
  if (!list) return;
  const extensions = childOoxmlElements(list, a, 'ext');
  const uri = (node: Element): string | undefined => getOoxmlAttribute(node, '', 'uri')?.toUpperCase();
  if (key === 'dpi') return extensions.filter((node: Element) => uri(node) === '{28A0092B-C50C-407E-A947-70E740481C1C}')
    .flatMap((node: Element) => childOoxmlElements(node, ns.drawing2010, 'useLocalDpi'))[0];
  const expected = (key === 'svg' ? PPTX_SVG_EXTENSION_URI : PPTX_PHOTO_EXTENSION_URI).replace(/[{}]/gu, '');
  const container = extensions.find((node: Element) => uri(node)?.replace(/[{}]/gu, '') === expected);
  return container && (key === 'svg' ? childOoxmlElements(container, ns.drawingSvg, 'svgBlip')
    : childOoxmlElements(container, ns.drawing2010, 'imgProps'))[0];
}

type Measurements = { width: number; height: number; dpiX?: number; dpiY?: number };
const defaultDpi = 96;
const emuPerInch = 914400;
const cssUnits: Readonly<Record<string, number>> = { '': 1, px: 1, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, pt: 96 / 72, pc: 16, q: 96 / 101.6 };

function cssLength(value: string | undefined): number | undefined {
  const match = value?.trim().match(/^([+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)\s*(px|in|cm|mm|pt|pc|q)?$/iu);
  if (!match) return undefined;
  const size = Number(match[1]) * (cssUnits[match[2]?.toLowerCase() ?? ''] ?? NaN);
  return Number.isFinite(size) && size > 0 ? size : undefined;
}

export function isPptxSvg(bytes: Uint8Array): boolean {
  return Boolean(svgRoot(bytes));
}

function svgRoot(bytes: Uint8Array) {
  try {
    if (bytes.byteLength > 12 * 1024 * 1024) return undefined;
    const source = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    if (/<!DOCTYPE\b/iu.test(source)) return undefined;
    const { children } = parseOoxmlXml(source, 'SVG picture', { maxElements: 100_000, maxDepth: 256 });
    const svg = children.find(node => node.kind === 'element');
    return svg?.name.localName === 'svg' && svg.name.namespaceUri === 'http://www.w3.org/2000/svg' ? svg : undefined;
  } catch {
    return undefined;
  }
}

export function pptxPictureMeasurements(bytes: Uint8Array, mime: string): Measurements | undefined {
  const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (mime === PPTX_SVG_MIME) {
    const svg = svgRoot(data);
    if (!svg) return undefined;
    const attr = (name: string) => svg.attributes.find(item => item.name.localName === name && !item.name.namespaceUri)?.value;
    const width = cssLength(attr('width'));
    const height = cssLength(attr('height'));
    const box = attr('viewBox')?.trim().split(/[\s,]+/u).map(Number);
    if (width && height) return { width, height };
    if (box?.length === 4 && box.every(Number.isFinite) && itemAt(box, 2) > 0 && itemAt(box, 3) > 0) {
      const ratio = itemAt(box, 2) / itemAt(box, 3);
      return { width: width ?? (height ? height * ratio : itemAt(box, 2)), height: height ?? (width ? width / ratio : itemAt(box, 3)) };
    }
    return undefined;
  }
  let size: Measurements | undefined;
  if (mime === 'image/png' && data.length >= 33 && data.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))
    && data.toString('ascii', 12, 16) === 'IHDR') {
    size = { width: data.readUInt32BE(16), height: data.readUInt32BE(20) };
    for (let at = 33; at + 12 <= data.length;) {
      const length = data.readUInt32BE(at);
      const type = data.toString('ascii', at + 4, at + 8);
      if (type === 'IDAT' || type === 'IEND' || length + 12 > data.length - at) break;
      if (type === 'pHYs' && length === 9 && data[at + 16] === 1) {
        size.dpiX = data.readUInt32BE(at + 8) * .0254;
        size.dpiY = data.readUInt32BE(at + 12) * .0254;
      }
      at += length + 12;
    }
  } else if (mime === 'image/gif' && data.length >= 13 && /^GIF8[79]a$/u.test(data.toString('ascii', 0, 6))) {
    size = { width: data.readUInt16LE(6), height: data.readUInt16LE(8) };
  } else if (mime === 'image/jpeg') {
    size = jpegMeasurements(data);
  } else if (mime === 'image/bmp' && data.length >= 26 && data.toString('ascii', 0, 2) === 'BM') {
    const dib = data.readUInt32LE(14);
    if (dib === 12) size = { width: data.readUInt16LE(18), height: data.readUInt16LE(20) };
    else if (dib >= 40 && data.length >= 54) size = { width: data.readInt32LE(18), height: Math.abs(data.readInt32LE(22)),
      dpiX: data.readInt32LE(38) * .0254, dpiY: data.readInt32LE(42) * .0254 };
  } else if (mime === 'image/tiff') {
    const tiff = tiffMeasurements(data);
    if (tiff) size = oriented(tiff);
  }
  return size && size.width > 0 && size.height > 0 ? size : undefined;
}

function jpegMeasurements(data: Buffer): Measurements | undefined {
  if (data[0] !== 0xff || data[1] !== 0xd8) return undefined;
  let size: Measurements | undefined;
  let exif: TiffMeasurements | undefined;
  let dpiX: number | undefined, dpiY: number | undefined;
  for (let cursor = 2; cursor + 4 <= data.length && data[cursor++] === 0xff;) {
    while (data[cursor] === 0xff) cursor++;
    const marker = data[cursor++];
    if (marker === 0xda || marker === 0xd9 || cursor + 2 > data.length) break;
    const length = data.readUInt16BE(cursor);
    if (length < 2 || cursor + length > data.length) break;
    const content = cursor + 2;
    if (marker === 0xe0 && length >= 14 && data.toString('ascii', content, content + 5) === 'JFIF\0') {
      const unit = data[content + 7] === 1 ? 1 : data[content + 7] === 2 ? 2.54 : 0;
      dpiX = data.readUInt16BE(content + 8) * unit;
      dpiY = data.readUInt16BE(content + 10) * unit;
    }
    if (marker === 0xe1 && data.toString('ascii', content, content + 6) === 'Exif\0\0') {
      exif = tiffMeasurements(data.subarray(content + 6, cursor + length));
    }
    if (marker !== undefined && marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker) && length >= 7) {
      size = { height: data.readUInt16BE(content + 1), width: data.readUInt16BE(content + 3) };
    }
    cursor += length;
  }
  return size && oriented(omitUndefined({ ...size, dpiX: exif?.dpiX ?? dpiX, dpiY: exif?.dpiY ?? dpiY, orientation: exif?.orientation }));
}

type TiffMeasurements = Measurements & { orientation?: number };
function tiffMeasurements(data: Buffer): TiffMeasurements | undefined {
  if (data.length < 8) return undefined;
  const endian = data.toString('ascii', 0, 2);
  if (endian !== 'II' && endian !== 'MM') return undefined;
  const u16 = (offset: number) => endian === 'II' ? data.readUInt16LE(offset) : data.readUInt16BE(offset);
  const u32 = (offset: number) => endian === 'II' ? data.readUInt32LE(offset) : data.readUInt32BE(offset);
  if (u16(2) !== 42) return undefined;
  const start = u32(4);
  if (start < 8 || start + 2 > data.length) return undefined;
  const count = u16(start);
  if (start + 2 + count * 12 > data.length) return undefined;
  const tags = new Map<number, number>();
  for (let offset = start + 2; offset < start + 2 + count * 12; offset += 12) {
    const tag = u16(offset), type = u16(offset + 2);
    if (![256, 257, 274, 282, 283, 296].includes(tag) || u32(offset + 4) !== 1) continue;
    if (type === 3) tags.set(tag, u16(offset + 8));
    if (type === 4) tags.set(tag, u32(offset + 8));
    if (type === 5) {
      const valueAt = u32(offset + 8);
      if (valueAt + 8 <= data.length && u32(valueAt + 4)) tags.set(tag, u32(valueAt) / u32(valueAt + 4));
    }
  }
  const horizontal = tags.get(282), vertical = tags.get(283);
  const unit = tags.get(296) === 3 ? 2.54 : tags.get(296) === 2 ? 1 : 0;
  return { width: tags.get(256) ?? 0, height: tags.get(257) ?? 0, ...optionalField('orientation', tags.get(274)),
    ...optionalField('dpiX', unit && horizontal ? horizontal * unit : undefined),
    ...optionalField('dpiY', unit && vertical ? vertical * unit : undefined) };
}

function oriented(size: TiffMeasurements): Measurements {
  const turn = (size.orientation ?? 0) >= 5 && (size.orientation ?? 0) <= 8;
  return turn ? omitUndefined({ width: size.height, height: size.width, dpiX: size.dpiY, dpiY: size.dpiX }) : size;
}

export function fitPptxPicture(slot: { x: number; y: number; width: number; height: number },
  dimensions: { width: number; height: number }) {
  const scale = Math.min(slot.width / dimensions.width, slot.height / dimensions.height);
  const width = Math.max(1, Math.round(dimensions.width * scale));
  const height = Math.max(1, Math.round(dimensions.height * scale));
  return { x: slot.x + Math.round((slot.width - width) / 2), y: slot.y + Math.round((slot.height - height) / 2), width, height };
}

export function pptxNaturalPictureSize(bytes: Uint8Array, mime: string) {
  return pptxPhysicalPictureSize(bytes, mime)?.naturalSize;
}

export function pptxPhysicalPictureSize(bytes: Uint8Array, mime: string) {
  const value = pptxPictureMeasurements(bytes, mime);
  if (!value) return undefined;
  const units = (pixels: number, dpi: number | undefined) => Math.max(1, Math.round(pixels * emuPerInch / (dpi && dpi > 0 ? dpi : defaultDpi)));
  const width = units(value.width, value.dpiX);
  const height = units(value.height, value.dpiY);
  if (width > 27273042316900 || height > 27273042316900) return undefined;
  return { naturalSize: Object.freeze({ width, height }),
    ...(value.dpiX || value.dpiY ? { sourceDpi: Object.freeze({ x: value.dpiX, y: value.dpiY }) } : {}) };

}
