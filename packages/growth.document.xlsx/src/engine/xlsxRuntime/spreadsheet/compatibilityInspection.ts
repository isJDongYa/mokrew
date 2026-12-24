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
import type { WorkbookSourceRow, WorkbookSourceSpan, WorkbookSourceView } from '@mokrew/contracts/spreadsheet-package';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { resolveXlsxWorkbookPart } from './package.js';

type QName = { qualifiedName: string; namespaceUri: string; localName: string };
type Attribute = { name: QName; value: string };
type Element = { kind: 'element'; name: QName; attributes: Attribute[]; children: Node[] };
type Node = Element | { kind: string };
type Range = { start: number; end: number };
type AttributeRange = { start: number; valueStart: number; valueEnd: number };

type Entries = ReadonlyMap<string, Uint8Array>;
type RecordRow = Omit<WorkbookSourceRow, 'source'> & { anchor: { range: Range; id: string } };
type AttributeEntry = { node: Element; attribute: Attribute; location: AttributeRange; path: string; occurrence: number };

const defaultPage = 32;
const recordPreviewSize = 640;
const valueChunkSize = 4096;
const compatibility = OOXML_NAMESPACE.markupCompatibility;
const xmlPart = (path: string, type?: string) => path.endsWith('.xml') || path.endsWith('.rels') || /(?:\+|\/)xml$/u.test(type ?? '');
const expanded = (name: QName) => name.namespaceUri ? '{' + name.namespaceUri + '}' + name.localName : name.localName;
const isElement = (node: Node): node is Element => node.kind === 'element';

function lineColumn(lines: number[], offset: number) {
  let low = 0, high = lines.length;
  while (low + 1 < high) {
    const next = low + Math.floor((high - low) / 2);
    if (itemAt(lines, next) <= offset) low = next;
    else high = next;
  }
  return { line: low + 1, column: offset - itemAt(lines, low) + 1 };
}

function readCompatibility(bytes: Uint8Array, part: string) {
  const text = decodeOoxmlXmlSource(bytes);
  const lines = [0, ...Array.from(text.matchAll(/\r\n|[\r\n]/gu), match => match.index + match[0].length)];
  const locations = new WeakMap<Element, Range>();
  const attributeLocations = new WeakMap<Attribute, AttributeRange>();
  const ast = parseOoxmlXml(text, part, { locations, attributeLocations });
  const traces: RecordRow[] = [];
  const preserved = new WeakSet<Attribute>();
  let diagnostic: string | undefined;
  const range = (node: Element, attribute?: Attribute): Range => {
    if (attribute) {
      const candidate = attributeLocations.get(attribute);
      if (candidate) return { start: candidate.start, end: candidate.valueEnd + 1 };
    }
    const source=locations.get(node);
    if(!source)throw new Error('Unknown XLSX compatibility source location');
    return source;
  };
  const row = (category: RecordRow['category'], node: Element, attribute?: Attribute): RecordRow => {
    const position = range(node, attribute);
    const name = attribute?.name ?? node.name;
    return { category, name: name.qualifiedName, qualifiedName: expanded(name), anchor: {
      range: position, id: 'xlsx:xml:' + part + '#' + position.start + '-' + position.end },
      ...(attribute ? { value: text.slice(position.start, position.end) } : {}) };
  };
  const cellAddress = (node: Element) => (node.name.namespaceUri === OOXML_NAMESPACE.spreadsheetml || node.name.namespaceUri === OOXML_NAMESPACE.strictSpreadsheetml)
    && node.name.localName === 'c' ? node.attributes.find(({ name }) => !name.namespaceUri && name.localName === 'r')?.value : undefined;
  type ElementEntry = { node: Element; parentName?: string; path: string; occurrence: number };
  function* elements(children: Node[], path = '', parentName?: string): Generator<ElementEntry, void, void> {
    const occurrences = new Map<string, number>();
    for (const node of children) {
      if (!isElement(node)) continue;
      const name = expanded(node.name);
      const occurrence = (occurrences.get(name) ?? 0) + 1;
      occurrences.set(name, occurrence);
      const ownerPath = path + '/' + node.name.qualifiedName + '[' + occurrence + ']';
      yield { node, ...optionalField('parentName', parentName), path: ownerPath, occurrence };
      yield* elements(node.children, ownerPath, name);
    }
  }
  function* nodes(): Generator<RecordRow, void, void> {
    for (const { node, parentName, path, occurrence } of elements(ast.children)) {
      const entry = row('node',node);
      const { start, end } = entry.anchor.range;
      const cell = cellAddress(node);
      yield { ...entry, ...(cell ? { cell } : {}),
        element: { ...optionalField('parent', parentName), path, occurrence, length: end - start } };
    }
  }
  function* attributes(): Generator<AttributeEntry, void, void> {
    for (const { node, path, occurrence } of elements(ast.children)) {
      for (const attribute of node.attributes) {
        const location = attributeLocations.get(attribute);
        if (!location) throw new Error('Cannot locate workbook XML attribute ' + attribute.name.qualifiedName);
        yield { node, attribute, location, path, occurrence };
      }
    }
  }
  try {
    processMarkupCompatibility(ast, SUPPORTED_XLSX_NAMESPACES, {
      validateOrder: true, validateDirectives: true,
      onPreserve(_element: Element, attribute?: Attribute) {
        if (attribute) preserved.add(attribute);
      },
      onScope(node: Element, scope: ReadonlyMap<string, string>) {
        for (const directive of node.attributes) {
          if (directive.name.namespaceUri !== compatibility) continue;
          const prefixes = directive.value.split(/[ \t\r\n]+/u)
            .map(value => itemAt(value.split(':', 1), 0)).filter(Boolean);
          const bindings = [...new Set(prefixes)].map(prefix => ({ prefix, namespace: scope.get(prefix) ?? '' }));
          traces.push({ ...row('scope', node, directive), directive: directive.value, bindings });
        }
      },
      onElement(original: Element, projected: Element) {
        if (original.attributes.length === projected.attributes.length) return;
        const kept = new Set(projected.attributes.map(({ name }) => expanded(name)));
        for (const attribute of original.attributes) {
          if (attribute.name.namespaceUri !== compatibility && !preserved.has(attribute) && !kept.has(expanded(attribute.name))) traces.push(row('removed', original, attribute));
        }
      },
      onUnknown(_kind: string, _name: QName, node: Element, attribute?: Attribute) {
        traces.push(row('unknown', node, attribute));
      },
      onAlternate({choices, selected}, node) {
        traces.push({ ...row('alternate', node), selected, choices: choices.map(({requires, supported}) => ({
          supported, requires: requires.map(({prefix, namespace}) => ({prefix, ...optionalField('namespace', namespace)})),
        })) });
      },
    });
  } catch (error) { diagnostic = error instanceof Error ? error.message : String(error) }
  return { text, lines, traces, nodes, attributes, diagnostic };
}

type Source = ReturnType<typeof readCompatibility>;

function boundedSlice(text: string, start: number, end: number, limit: number): string {
  let stop = Math.min(end, start + limit);
  if (stop < end && /[\uDC00-\uDFFF]/u.test(text.charAt(stop))) stop--;
  return text.slice(start, stop);
}

function readOffset(value: unknown): number {
  if (value === undefined) return 0;
  if (typeof value === 'number' && Number.isSafeInteger(value) && value >= 0) return value;
  throw new Error('Invalid workbook XML source position');
}

function valueChunk(text:string,start:number,end:number,offset:number) {
  const length=end-start;
  if (offset>length || offset>0 && offset<length && /[\uDC00-\uDFFF]/u.test(text.charAt(start+offset))) {
    throw new Error('Invalid workbook XML source value position');
  }
  return {value:boundedSlice(text,start+offset,end,valueChunkSize),offset,length};
}

function sourceSpan(part: string, lines: number[], range: Range, id: string): WorkbookSourceSpan {
  const native = createNodeMeta({ nodeId: id, sourceAnchor: { containerId: 'xlsx-package', locator: part, sourceSpan: range } });
  return { id: native.nodeId, ...range, ...lineColumn(lines, range.start) };
}

function inspectAttributes(source: Source, part: string, revision: string, request: Record<string, unknown>, signal?: AbortSignal) {
  const { text, lines } = source;
  const rows: WorkbookSourceRow[] = [];
  const offset = readOffset(request.offset);
  if (request.attributePosition !== undefined) {
    if (request.revision !== revision) throw new Error('The source part changed. Search for the attribute again.');
    const position = readOffset(request.attributePosition);
    for (const { location } of source.attributes()) {
      signal?.throwIfAborted();
      if (location.start < position) continue;
      if (location.start > position) break;
      const { valueStart, valueEnd } = location;
      return { rows, offset, total: 0, revision, valueChunk: valueChunk(text,valueStart,valueEnd,offset) };
    }
    throw new Error('Could not find the workbook XML attribute');
  }
  const query = typeof request.query === 'string' ? request.query.slice(0, 192).trim().toLowerCase().split(/\s+/u).filter(Boolean) : [];
  const matchRaw = query.some(token => token.includes('&'));
  let total = 0;
  for (const { node, attribute, path, occurrence, location } of source.attributes()) {
    signal?.throwIfAborted();
    const { start, valueStart, valueEnd } = location;
    const owner = expanded(node.name);
    const name = attribute.name.qualifiedName;
    const qualifiedName = expanded(attribute.name);
    if (query.length) {
      const searchable = [owner, '@' + name, qualifiedName, path, attribute.value];
      if (matchRaw) searchable.push(text.slice(valueStart, valueEnd));
      const lower = searchable.map(item => item.toLowerCase());
      if (!query.every(token => lower.some(value => value.includes(token)))) continue;
    }
    if (total >= offset && rows.length < defaultPage) {
      const end = valueEnd + 1;
      const span = sourceSpan(part, lines, { start, end }, 'xlsx:xml:' + part + '#' + start + '-' + end);
      rows.push({ category: 'attribute', name, qualifiedName, source: span,
        attribute: { owner, path, occurrence, length: valueEnd - valueStart, quote: text.charAt(valueStart - 1) },
        value: boundedSlice(text, valueStart, valueEnd, recordPreviewSize) });
    }
    total++;
  }
  return { rows, offset, total, revision };
}

export function workbookCompatibilityInspection() {
  let listing: { entries: Entries; parts: string[]; workbook: string } | undefined;
  let active: { bytes: Uint8Array; part: string; source: Source; revision?: string } | undefined;
  return (entries: Entries, request: Record<string, unknown>, signal?: AbortSignal): WorkbookSourceView => {
    signal?.throwIfAborted();
    if (listing?.entries !== entries) {
      const pkg = parseOoxmlPackageModel(entries);
      listing = { entries, workbook: resolveXlsxWorkbookPart(entries, pkg),
        parts: [...entries.keys()].filter(path => xmlPart(path, ooxmlContentTypeForPart(pkg.contentTypes, path))).sort() };
    }
    const part = typeof request.part === 'string' ? request.part : listing.workbook;
    if (!listing.parts.includes(part)) throw new Error('请选择当前工作簿内的 XML 部件');
    const bytes = entries.get(part);
    if (!bytes) throw new Error('Missing XLSX compatibility part');
    if (active?.bytes !== bytes || active.part !== part) active = { bytes, part, source: readCompatibility(bytes, part) };
    const { text, lines, traces, nodes, diagnostic } = active.source;
    if (request.mode === 'attributes') {
      const revision = active.revision ??= sha256Hex(bytes);
      return { parts: listing.parts, part, partLength: text.length, pageSize: defaultPage,
        ...inspectAttributes(active.source, part, revision, request, signal), ...(diagnostic ? { diagnostic } : {}) };
    }
    const inspectNodes=request.mode==='nodes';
    const revision=inspectNodes?(active.revision??=sha256Hex(bytes)):undefined;
    if (inspectNodes && request.elementPosition!==undefined) {
      if (request.revision!==revision) throw new Error('The source part changed. Search for the element again.');
      const position=readOffset(request.elementPosition);
      const offset=readOffset(request.offset);
      for (const {anchor} of nodes()) {
        signal?.throwIfAborted();
        const {start,end}=anchor.range;
        if (start<position) continue;
        if (start>position) break;
        return {parts:listing.parts,part,partLength:text.length,rows:[],total:0,offset,pageSize:defaultPage,...optionalField('revision', revision),
          valueChunk:valueChunk(text,start,end,offset)};
      }
      throw new Error('Could not find the workbook XML element');
    }
    const offset = typeof request.offset === 'number' && Number.isSafeInteger(request.offset) ? Math.max(0, request.offset) : 0;
    const query = typeof request.query === 'string' ? request.query.slice(0, 192).trim().toLowerCase() : '';
    const address = inspectNodes && /^[a-z]{1,3}[1-9]\d{0,6}$/u.test(query);
    const terms=inspectNodes?query.split(/\s+/u).filter(Boolean):[query];
    const rows: WorkbookSourceRow[] = [];
    let total = 0;
    for (const item of inspectNodes ? nodes() : traces) {
      signal?.throwIfAborted();
      const { anchor, ...properties } = item;
      const searchable = [item.name,item.qualifiedName,item.cell??'',item.value??'',item.directive??'',
        item.element?.path??'',item.element?.parent??''].map(value=>value.toLowerCase());
      const matches = address ? item.cell?.toLowerCase() === query : terms.every(term => {
        if (inspectNodes && term.startsWith('path=')) return item.element?.path.toLowerCase()===term.slice(5);
        if (inspectNodes && term.startsWith('name=')) return item.qualifiedName.toLowerCase()===term.slice(5);
        return searchable.some(value=>value.includes(term));
      });
      if (query && !matches) continue;
      if (total >= offset && rows.length < defaultPage) {
        const source = sourceSpan(part, lines, anchor.range, anchor.id);
        const raw = properties.value ?? boundedSlice(text, anchor.range.start, anchor.range.end, recordPreviewSize);
        rows.push({ ...properties, source, value: raw });
      }
      total++;
    }
    return { parts: listing.parts, part, partLength: text.length, rows, total, offset, pageSize: defaultPage,
      ...(revision ? {revision} : {}), ...(diagnostic ? { diagnostic } : {}) };
  };
}
