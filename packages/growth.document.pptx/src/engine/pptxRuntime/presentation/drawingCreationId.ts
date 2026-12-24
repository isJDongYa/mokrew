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
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Element = { name: ReturnType<typeof ooxmlName>; children: { kind: string }[]; kind: string };
const extensionUri = '{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}';
const a16 = 'http://schemas.microsoft.com/office/drawing/2014/main';
const guid = /^\{[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\}$/iu;

// Only the single, well-formed identity below cNvPr owns the drawing.
// Unknown extension namespaces and malformed / ambiguous data stay opaque.
export function drawingMarker(identity: Element | undefined, drawing: string): Element | undefined {
  if (!identity) return;
  const markers = childOoxmlElements(identity, drawing, 'extLst')
    .flatMap((list: Element) => childOoxmlElements(list, drawing, 'ext'))
    .filter((item: Element) => getOoxmlAttribute(item, '', 'uri')?.toUpperCase() === extensionUri)
    .flatMap((item: Element) => childOoxmlElements(item, a16, 'creationId'));
  return markers.length === 1 && guid.test(getOoxmlAttribute(markers[0], '', 'id') ?? '') ? markers[0] : undefined;
}

export function readPptxDrawingId(identity: Element | undefined, drawing: string): string | undefined {
  const marker = drawingMarker(identity, drawing);
  return marker && getOoxmlAttribute(marker, '', 'id');
}

export function writePptxDrawingId(identity: Element, drawing: string, value: string) {
  const marker = drawingMarker(identity, drawing);
  if (marker) setOoxmlAttribute(marker, ooxmlName('', 'id', ''), value);
}
