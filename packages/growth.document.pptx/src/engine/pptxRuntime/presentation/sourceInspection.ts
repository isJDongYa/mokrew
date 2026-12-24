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
import type { OoxmlXmlParseLimits } from '@mokrew/document/opc/ooxml/index';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { namespaceUri: string; localName: string; qualifiedName: string };
type Attribute = { name: Name; value: string };
type Element = { kind: 'element'; name: Name; attributes: Attribute[]; children: Child[] };
type Child = Element | { kind: string };
type Span = { start: number; end: number };
type AttributeSpan = { start: number; valueStart: number; valueEnd: number };
type Value = string | number | boolean | undefined;
type Result = { key: string; detail: Record<string, Value> & { position: number } };
type SourceOffsets = { raw?: unknown; decoded?: unknown };
type AttributeSelection = { name: string; path: string; offsets: SourceOffsets };

const expanded = ({ namespaceUri, localName }: Name) => namespaceUri ? '{' + namespaceUri + '}' + localName : localName;
const previewLimit = 768;
const valuePageSize = 16_384;

function textBoundary(value: string, index: number) {
  return /[\uDC00-\uDFFF]/u.test(value.charAt(index)) ? index - 1 : index;
}

function valuePage(text: string, requested: unknown) {
  const validOffset = typeof requested === 'number' && Number.isSafeInteger(requested) ? Math.max(0, requested) : 0;
  const offset = textBoundary(text, Math.min(validOffset, text.length));
  const end = textBoundary(text, Math.min(offset + valuePageSize, text.length));
  return { text: text.slice(offset, end), offset, next: end < text.length ? end : undefined, length: text.length };
}

function attributeText(source: string, value: string, valueStart: number, valueEnd: number, offsets?: SourceOffsets) {
  if (!offsets) {
    const cut = textBoundary(source, Math.min(valueEnd, valueStart + previewLimit));
    const decodedEnd = textBoundary(value, Math.min(value.length, previewLimit));
    return { raw: source.slice(valueStart, cut), value: value.slice(0, decodedEnd),
      truncated: cut < valueEnd || decodedEnd < value.length || undefined };
  }
  const raw = valuePage(source.slice(valueStart, valueEnd), offsets.raw);
  const decoded = valuePage(value, offsets.decoded);
  return { raw: raw.text, value: decoded.text, rawLength: raw.length, valueLength: decoded.length,
    rawOffset: raw.offset, valueOffset: decoded.offset, rawNextOffset: raw.next, valueNextOffset: decoded.next,
    truncated: raw.offset > 0 || decoded.offset > 0 || raw.next !== undefined || decoded.next !== undefined || undefined };
}

function coordinate(lines: readonly number[], start: number) {
  let low = 0, high = lines.length;
  while (low + 1 < high) {
    const middle = low + Math.floor((high - low) / 2);
    if (itemAt(lines, middle) <= start) low = middle;
    else high = middle;
  }
  return { line: low + 1, column: start - itemAt(lines, low) + 1 };
}

function* records(nodes: Child[], source: string, locations: WeakMap<Element, Span>,
  attributes: WeakMap<Attribute, AttributeSpan>, section: 'source-elements' | 'source-attributes',
  part: string, selection?: AttributeSelection, path = '', parent?: string): Generator<Result, void, void> {
  const occurrences = new Map<string, number>();
  for (const child of nodes) {
    if (child.kind !== 'element') continue;
    const element = child as Element;
    const name = expanded(element.name);
    const number = (occurrences.get(name) ?? 0) + 1;
    occurrences.set(name, number);
    const ownerPath = path + '/' + name + '[' + number + ']';
    if (section === 'source-elements') {
      const bounds = locations.get(element);
      if (!bounds) throw new Error('PPTX element has no source location');
      const { start, end } = bounds;
      yield { key: element.name.qualifiedName, detail: { name, parent, path: ownerPath, part, position: start,
        end, length: end - start } };
    } else {
      for (const attribute of element.attributes) {
        const range = attributes.get(attribute);
        if (!range) throw new Error('Cannot locate presentation XML attribute ' + attribute.name.qualifiedName);
        const { start, valueStart, valueEnd } = range;
        const attributeName = expanded(attribute.name);
        const offsets = selection?.path === ownerPath && selection.name === attributeName ? selection.offsets : undefined;
        yield { key: '@' + attribute.name.qualifiedName, detail: { name: attributeName, parent: name,
          path: ownerPath, part, position: start, end: valueEnd + 1, length: valueEnd - valueStart,
          quote: source.charAt(valueStart - 1), ...attributeText(source, attribute.value, valueStart, valueEnd, offsets) } };
      }
    }
    yield* records(element.children, source, locations, attributes, section, part, selection, ownerPath, name);
  }
}

export function inspectPresentationXmlSource(bytes: Uint8Array, part: string, section: 'source-elements' | 'source-attributes',
  query: string, offset: number, pageSize: number, sourceOffsets: SourceOffsets, signal?: AbortSignal) {
  const source = decodeOoxmlXmlSource(bytes);
  const locations = new WeakMap<Element, Span>();
  const attributes = new WeakMap<Attribute, AttributeSpan>();
  const parsed = parseOoxmlXml(source, part, (section === 'source-elements' ? { locations } : { attributeLocations: attributes }) as OoxmlXmlParseLimits) as { children: Child[] };
  const lines = [0];
  for (const match of source.matchAll(/\r\n|[\r\n]/gu)) lines.push(match.index + match[0].length);
  const terms = query.split(/\s+/u).filter(Boolean).map(value => {
    const exact = /^(name|path|parent)=(.+)$/u.exec(value);
    return exact ? { field: exact[1], value: exact[2] } : { value: value.toLowerCase() };
  });
  const selectedName = terms.find(term => term.field === 'name')?.value;
  const selectedPath = terms.find(term => term.field === 'path')?.value;
  const selection = section === 'source-attributes' && selectedName && selectedPath
    ? { name: selectedName, path: selectedPath, offsets: sourceOffsets } : undefined;
  const rows: Result[] = [];
  let total = 0;
  for (const row of records(parsed.children, source, locations, attributes, section, part, selection)) {
    signal?.throwIfAborted();
    if (terms.length) {
      const fields = [row.key, ...Object.values(row.detail)].map(value => String(value ?? '').toLowerCase());
      if (!terms.every(term => term.field ? row.detail[term.field] === term.value
        : fields.some(value => value.includes(term.value ?? '')))) continue;
    }
    if (total >= offset && rows.length < pageSize) {
      rows.push({ ...row, detail: { ...row.detail, ...coordinate(lines, row.detail.position) } });
    }
    total++;
  }
  return { rows, total };
}
