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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

const FONT_ELEMENTS = new Set(['latin', 'ea', 'cs', 'sym', 'font', 'buFont']);
const FONT_ROOT_NAMESPACES = new Set<string>([
  OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml, OOXML_NAMESPACE.presentationml,
  OOXML_NAMESPACE.strictPresentationml, OOXML_NAMESPACE.chart, OOXML_NAMESPACE.strictChart, OOXML_NAMESPACE.diagram,
]);

export type PptxTypefaceElement = {
  readonly name?: { readonly namespaceUri: string; readonly localName: string };
  readonly attributes?: readonly {
    readonly name: { readonly namespaceUri: string; readonly localName: string };
    readonly value: string;
  }[];
};

export function pptxTypefaceKey(value: string) {
  return value.trim().normalize('NFC').toLowerCase();
}

// A theme placeholder is a reference. Unify the real typefaces in the theme
// without replacing the reference itself or remapping symbol glyphs.
export function pptxMatchesTypeface(family: string, source: string | null) {
  const key = pptxTypefaceKey(family);
  return source === null ? Boolean(key) && !key.startsWith('+')
    && !/^(?:wingdings(?: [23])?|webdings|symbol|marlett)$/u.test(key) : key === source;
}

export function pptxTypefacePart(part: string, contentType?: string) {
  return part.endsWith('.xml') && /(?:presentationml\.|drawingml\.|\.theme(?:Override)?\+xml$)/u.test(contentType ?? '');
}

export function pptxTypefaceRoot(node: PptxTypefaceElement | undefined) {
  return node?.name && FONT_ROOT_NAMESPACES.has(node.name.namespaceUri);
}

export function pptxTypefaceAttribute(node: PptxTypefaceElement) {
  const namespace = node.name?.namespaceUri;
  if ((namespace !== OOXML_NAMESPACE.drawingml && namespace !== OOXML_NAMESPACE.strictDrawingml)
    || !node.name || !FONT_ELEMENTS.has(node.name.localName)) return undefined;
  return node.attributes?.find(({ name }) => name.namespaceUri === '' && name.localName === 'typeface');
}
