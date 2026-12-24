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
import type { WordSourceAttribute, WordSourceAttributes, WordSourcePart } from '@mokrew/contracts/word-conformance';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { originalDocxXmlPartBytes, type DocxXmlPart } from './ast/xmlPart.js';
import { sourceAttributeLocations } from './parser/xmlPart.js';
import { decodeOoxmlXmlSource } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { qualifiedName: string; namespaceUri: string; localName: string };
type Attribute = { name: Name; value: string };
type Element = { kind: 'element'; name: Name; attributes: Attribute[]; children: Node[] };
type Node = Element | { kind: Exclude<string, 'element'> };
type Location = { start: number; valueStart: number; valueEnd: number };
type Record = { owner: Element; path: Path; occurrence: number; attribute: Attribute; location: Location };
type Path = { parent?: Path; segment: string };

const pageSize = 32;
const previewSize = 180;
const valueSize = 4096;
const isXml = (part: WordSourcePart) => part.path === '[Content_Types].xml'
  || /\.(?:xml|rels)$/iu.test(part.path) || /(?:\+|\/)xml$/iu.test(part.contentType ?? '');
const expandedName = (name: Name) => name.namespaceUri ? '{' + name.namespaceUri + '}' + name.localName : name.localName;
const partRank = (path: string, main: string) => path === main ? 0 : path === '[Content_Types].xml' ? 2 : 1;

export function wordSourceParts(parts: readonly WordSourcePart[], mainPart: string): WordSourcePart[] {
  return parts.filter(isXml).sort((a, b) => partRank(a.path, mainPart) - partRank(b.path, mainPart) || a.path.localeCompare(b.path));
}

function isElement(node: Node): node is Element { return node.kind === 'element' }

function readSource(part: DocxXmlPart) {
  const bytes = originalDocxXmlPartBytes(part);
  const locations = bytes ? sourceAttributeLocations(part) : undefined;
  const source = locations && bytes ? decodeOoxmlXmlSource(bytes) : '';
  const parsed = part.tree;
  const lineStarts = [0];
  for (const match of source.matchAll(/\r\n|[\r\n]/gu)) lineStarts.push(match.index + match[0].length);
  return { source, locations, children: parsed.children, lineStarts };
}

type Source = ReturnType<typeof readSource>;

function* listAttributes(nodes: Node[], locations?: WeakMap<object, Location>, parent?: Path, cursor = { ordinal: 0 }): Generator<Record, void, void> {
  const counts = new Map<string, number>();
  for (const owner of nodes) {
    if (!isElement(owner)) continue;
    const name = expandedName(owner.name);
    const occurrence = (counts.get(name) ?? 0) + 1;
    counts.set(name, occurrence);
    const path = { ...optionalField('parent', parent), segment: owner.name.qualifiedName + '[' + occurrence + ']' };
    for (const attribute of owner.attributes) {
      const location = locations ? locations.get(attribute)
        : { start: cursor.ordinal++, valueStart: 0, valueEnd: attribute.value.length };
      if (!location) throw new Error('无法定位源 XML 属性 ' + attribute.name.qualifiedName);
      yield { owner, path, occurrence, attribute, location };
    }
    yield* listAttributes(owner.children, locations, path, cursor);
  }
}

function pathText(path: Path): string {
  const segments: string[] = [];
  for (let link: Path | undefined = path; link; link = link.parent) segments.push(link.segment);
  return '/' + segments.reverse().join('/');
}

function positionOf(lineStarts: number[], position: number) {
  let lower = 0, upper = lineStarts.length;
  while (lower + 1 < upper) {
    const middle = lower + Math.floor((upper - lower) / 2);
    if (itemAt(lineStarts, middle) <= position) lower = middle;
    else upper = middle;
  }
  return { line: lower + 1, column: position - itemAt(lineStarts, lower) + 1 };
}

function chunk(text: string, start: number, end: number, size: number) {
  let stop = Math.min(end, start + size);
  if (stop < end && /[\uDC00-\uDFFF]/u.test(text.charAt(stop))) stop--;
  return text.slice(start, stop);
}

function offsetFrom(value: unknown): number {
  if (value === undefined) return 0;
  if (typeof value === 'number' && Number.isSafeInteger(value) && value >= 0) return value;
  throw new Error('源 XML 的位置无效');
}

function projectRow(source: Source, row: Record, path: string): WordSourceAttribute {
  const { start, valueStart, valueEnd } = row.location;
  return { element: expandedName(row.owner.name), attribute: expandedName(row.attribute.name), authoredName: row.attribute.name.qualifiedName,
    elementPath: path, occurrence: row.occurrence, ...(source.locations ? positionOf(source.lineStarts, start) : { origin: 'ast' as const, line: 0, column: 0 }), position: start,
    preview: chunk(source.locations ? source.source : row.attribute.value, valueStart, valueEnd, previewSize),
    quote: source.locations ? source.source.charAt(valueStart - 1) : '', length: valueEnd - valueStart };
}

export function inspectWordSourceAttributes() {
  const cache = new WeakMap<DocxXmlPart, Source>();
  return (xml: DocxXmlPart, key: string, part: WordSourcePart, working: boolean, request: { query?: unknown; offset?: unknown;
    valuePosition?: unknown; valueOffset?: unknown; version?: unknown }, signal?: AbortSignal): WordSourceAttributes => {
    const source = cache.get(xml) ?? readSource(xml);
    cache.set(xml, source);
    const version = sha256Hex(Buffer.from(JSON.stringify([key, part.path])));
    signal?.throwIfAborted();
    const rows = listAttributes(source.children, source.locations);
    if (request.valuePosition !== undefined) {
      if (request.version !== version) throw new Error('源 XML 已更改，请重新查找该属性');
      const location = offsetFrom(request.valuePosition);
      let row: Record | undefined;
      for (const item of rows) {
        signal?.throwIfAborted();
        if (item.location.start < location) continue;
        row = item;
        break;
      }
      if (!row || row.location.start !== location) throw new Error('未找到该源 XML 属性');
      const offset = offsetFrom(request.valueOffset);
      const { valueStart, valueEnd } = row.location;
      const length = valueEnd - valueStart;
      const value = source.locations ? source.source : row.attribute.value;
      if (offset > length || offset > 0 && /[\uDC00-\uDFFF]/u.test(value.charAt(valueStart + offset))) {
        throw new Error('源 XML 属性值的位置无效');
      }
      const text = chunk(value, valueStart + offset, valueEnd, valueSize);
      const nextOffset = offset + text.length;
      return { kind: 'value', text, offset, length, ...(nextOffset < length ? { nextOffset } : {}) };
    }
    const offset = offsetFrom(request.offset);
    const pattern = typeof request.query === 'string' ? request.query.slice(0, 512).trim().toLowerCase().split(/\s+/u).filter(Boolean) : [];
    const rawFilter = pattern.some(token => token.includes('&'));
    const page: WordSourceAttribute[] = [];
    let total = 0;
    for (const row of rows) {
      signal?.throwIfAborted();
      const path = pattern.length ? pathText(row.path) : '';
      if (pattern.length) {
        const identity = [path, expandedName(row.owner.name), expandedName(row.attribute.name), '@' + row.attribute.name.qualifiedName,
          row.attribute.value].map(value => value.toLowerCase());
        if (source.locations && rawFilter) identity.push(source.source.slice(row.location.valueStart, row.location.valueEnd).toLowerCase());
        if (!pattern.every(token => identity.some(value => value.includes(token)))) continue;
      }
      if (total >= offset && page.length < pageSize) page.push(projectRow(source, row, path || pathText(row.path)));
      total++;
    }
    return { kind: 'attributes', part, version, rows: page, total, offset, pageSize, working };
  };
}
