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
import type { OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { decodeOoxmlXmlSource, parseOoxmlXml, serializeOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';

type Name = { qualifiedName: string; namespaceUri: string; localName: string };
type Attribute = { name: Name; value: string };
type Element = { name: Name; attributes: Attribute[] };
type Range = { start: number; end: number };
type Slot = Range & { key: string };
const compatibility = OOXML_NAMESPACE.markupCompatibility;
const branchNames = new Set(['AlternateContent', 'Choice', 'Fallback']);
const marker = /AlternateContent|PreserveElements|PreserveAttributes/u;

function sourceSlots(text: string, part: string): Slot[] {
  const locations = new WeakMap<Element, Range>();
  const attributeLocations = new WeakMap<Attribute, { start: number; valueStart: number; valueEnd: number }>();
  const ast = parseOoxmlXml(text, part, { locations, attributeLocations });
  const elements = new Set<Element>();
  const opaqueAttributes = new Map<Attribute, Element>();
  visitOoxmlElements(ast, (element: Element) => {
    if (element.name.namespaceUri === compatibility && branchNames.has(element.name.localName)) elements.add(element);
  });
  processMarkupCompatibility(ast, SUPPORTED_XLSX_NAMESPACES, {
    onPreserve(element: Element, attribute?: Attribute) {
      if (attribute) opaqueAttributes.set(attribute, element);
      else elements.add(element);
    },
  });
  const slots = [...elements].map(element => {
    const range=locations.get(element);
    if(!range)throw new Error('Unknown XLSX compatibility source location');
    return { ...range,
    key: 'element:' + serializeOoxmlXml({ kind: 'document', children: [element as OoxmlXmlNode] }) }; });
  for (const [attribute, owner] of opaqueAttributes) {
    const range = attributeLocations.get(attribute);
    if (!range) continue;
    const address = owner.attributes.find(({ name }) => !name.namespaceUri && name.localName === 'r')?.value;
    slots.push({ start: range.start, end: range.valueEnd + 1, key: JSON.stringify([
      'attribute', owner.name.namespaceUri, owner.name.localName, address, attribute.name.qualifiedName,
      attribute.name.namespaceUri, attribute.value,
    ]) });
  }
  return slots.sort((a, b) => a.start - b.start || b.end - a.end);
}

function draftsFrom(source: string, part: string) {
  const drafts = new Map<string, string[]>();
  if (!source.includes(compatibility) || !marker.test(source)) return drafts;
  for (const { start, end, key } of sourceSlots(source, part)) {
    const items = drafts.get(key) ?? [];
    items.push(source.slice(start, end));
    drafts.set(key, items);
  }
  return drafts;
}

export function retainWorkbookCompatibilityLexicals(original: ReadonlyMap<string, Uint8Array>) {
  const parsed = new Map<string, Map<string, string[]>>();
  return (next: Map<string, Uint8Array>) => {
    for (const part of next.keys()) {
      if(!part.endsWith('.xml'))continue;
      const bytes=next.get(part);
      if (!bytes) throw new Error('Missing XLSX compatibility part');
      const authored = original.get(part);
      if (!authored || Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).equals(authored)) continue;
      if (!Buffer.from(authored.buffer,authored.byteOffset,authored.byteLength).includes(compatibility)
          && !authored.includes(0)) continue;
      let drafts = parsed.get(part);
      if (!drafts) {
        drafts = draftsFrom(decodeOoxmlXmlSource(authored), part);
        parsed.set(part, drafts);
      }
      if (!drafts.size) continue;
      const output = decodeOoxmlXmlSource(bytes);
      if (!output.includes(compatibility) || !marker.test(output)) continue;
      const occurrences = new Map<string, number>();
      const patched: string[] = [];
      let offset = 0;
      for (const { start, end, key } of sourceSlots(output, part)) {
        const occurrence = occurrences.get(key) ?? 0;
        occurrences.set(key, occurrence + 1);
        const raw = drafts.get(key)?.[occurrence];
        // Slots are preordered, so an intact outer fragment already carries its descendants.
        if (raw === undefined || start < offset || raw === output.slice(start, end)) continue;
        patched.push(output.slice(offset, start), raw);
        offset = end;
      }
      if (patched.length) writeArchiveText(next, part, patched.join('') + output.slice(offset));
    }
    return next;
  };
}
