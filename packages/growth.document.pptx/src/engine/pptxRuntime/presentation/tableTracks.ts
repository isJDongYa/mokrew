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
import { itemAt, numbers } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { randomInt } from 'node:crypto';
import { getOoxmlAttribute, childOoxmlElements, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

type Track = 'row' | 'column';
type XmlNode = { name: ReturnType<typeof ooxmlName>; kind: string; children: { kind: string }[] };
const identityNamespace = 'http://schemas.microsoft.com/office/drawing/2014/main';
const tracks = {
  row: ['rowId', '{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}'],
  column: ['colId', '{9D8B030D-6E8A-4147-A177-3AD203B41FA5}'],
} as const;

// Missing extension IDs are legal in legacy tables. A malformed or ambiguous
// marker must not be mistaken for a missing ID and assigned a synthetic key.
export function readPptxTableTrack(node: XmlNode, kind: Track, onMarker?: (node: XmlNode) => void): { nativeId?: number; nativeIdIssue?: string } {
  const [localName, uri] = tracks[kind];
  const drawing = node.name.namespaceUri;
  const extensions = childOoxmlElements(node, drawing, 'extLst')
    .flatMap((list: XmlNode) => childOoxmlElements(list, drawing, 'ext'))
    .filter((item: XmlNode) => getOoxmlAttribute(item, '', 'uri')?.toUpperCase() === uri);
  if (!extensions.length) return {};
  if (extensions.length !== 1) return { nativeIdIssue: 'duplicate-marker' };
  const markers = childOoxmlElements(itemAt(extensions, 0), identityNamespace, localName);
  if (markers.length !== 1) return { nativeIdIssue: markers.length ? 'duplicate-marker' : 'missing-marker' };
  const raw: string | undefined = getOoxmlAttribute(markers[0], '', 'val')?.trim();
  const value = Number(raw);
  if (!raw || !/^(?:\+?\d+|-0+)$/u.test(raw) || value > 0xffffffff) return { nativeIdIssue: 'invalid-value' };
  onMarker?.(itemAt(markers, 0));
  return { nativeId: Math.abs(value) };
}

function readPptxTableTrackId(node: XmlNode, kind: Track) {
  return readPptxTableTrack(node, kind).nativeId;
}

export function allocatePptxTableTrackId(existing: readonly (number | undefined)[]): number | undefined {
  const assigned = new Set(existing.filter((value): value is number => value !== undefined));
  if (!assigned.size) return undefined;
  let value: number;
  do { value = randomInt(0x100000000) } while (assigned.has(value));
  return value;
}

export function preparePptxTableTrackClone(node: XmlNode, originals: readonly XmlNode[], kind: Track, identity?: number): void {
  const drawing = node.name.namespaceUri;
  const inherited = new Set(childOoxmlElements(node, drawing, 'extLst'));
  node.children = node.children.filter(child => !inherited.has(child as OoxmlXmlElement));
  const known = originals.map(item => readPptxTableTrackId(item, kind));
  const value = identity ?? allocatePptxTableTrackId(known);
  if (value === undefined) return;
  if (!Number.isInteger(value) || value < 0 || value > 0xffffffff || known.includes(value)) {
    throw new Error('PPTX table track identity must be an unused unsigned integer');
  }
  writePptxTableTrackId(node, kind, value);
}

export function writePptxTableTrackId(node: XmlNode, kind: Track, value: number | undefined): void {
  if (value === undefined) return;
  const current = readPptxTableTrackId(node, kind);
  if (current === value) return;
  if (current !== undefined) throw new Error('PPTX track identity disagrees with the committed grid');
  const drawing = node.name.namespaceUri;
  const [localName, uri] = tracks[kind];
  const existing = childOoxmlElements(node, drawing, 'extLst')[0];
  if (existing && childOoxmlElements(existing, drawing, 'ext').some((ext: XmlNode) =>
    getOoxmlAttribute(ext, '', 'uri')?.toUpperCase() === uri)) throw new Error('PPTX track has a malformed identity extension');
  const marker = ooxmlElement(ooxmlName('a16', localName, identityNamespace));
  setOoxmlAttribute(marker, ooxmlName('xmlns', 'a16', OOXML_NAMESPACE.xmlns), identityNamespace);
  setOoxmlAttribute(marker, ooxmlName('', 'val', ''), String(value));
  const extension: XmlNode = ooxmlElement(ooxmlName(node.name.prefix, 'ext', drawing));
  setOoxmlAttribute(extension, ooxmlName('', 'uri', ''), uri);
  extension.children.push(marker);
  const list: XmlNode = existing ?? ooxmlElement(ooxmlName(node.name.prefix, 'extLst', drawing));
  list.children.push(extension);
  if (!existing) node.children.push(list);
}

export function resizedPptxTableHeight(frame: number, before: number, after: number): number {
  return frame > 0 && before > 0 ? Math.max(1, Math.round(frame * (after / before))) : after;
}

export function distributePptxTableTracks(sizes: readonly number[]): number[] {
  if (sizes.some(size => !Number.isSafeInteger(size) || size <= 0)) throw new Error('PPTX table track sizes must be positive integers');
  const total = sizes.reduce((sum, size) => sum + size, 0);
  if (!Number.isSafeInteger(total)) throw new RangeError('PPTX table track total is too large');
  const average = Math.floor(total / sizes.length);
  const remainder = total % sizes.length;
  return sizes.map((_, index) => average + Number(index < remainder));
}

export function validatePptxTableTrackSizes(sizes: unknown, count: number): number[] {
  if (!numbers(sizes) || sizes.length !== count
    || Array.from(sizes).some(size => !Number.isSafeInteger(size) || size <= 0)) {
    throw new TypeError('PPTX table track sizes must provide a positive integer for each track');
  }
  return sizes;
}

export function pptxTableMarginInEmu(points: unknown, field: string): number {
  if (typeof points !== 'number' || !Number.isFinite(points) || points < 0) throw new TypeError(`PPTX ${field} must be nonnegative`);
  const emu = Math.round(points * 12_700);
  if (emu > 2_147_483_647) throw new RangeError(`PPTX ${field} must fit ST_Coordinate32`);
  return emu;
}
