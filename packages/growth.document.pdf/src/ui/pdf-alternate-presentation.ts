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
const svgNamespace = 'http://www.w3.org/2000/svg';
const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const xmlnsNamespace = 'http://www.w3.org/2000/xmlns/';

const elements = new Set([
  'svg', 'title', 'desc', 'g', 'defs', 'symbol', 'use', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon',
  'path', 'text', 'tspan', 'linearGradient', 'radialGradient', 'stop', 'clipPath', 'mask', 'pattern',
]);

const attributes = new Set([
  'id', 'viewBox', 'preserveAspectRatio', 'width', 'height', 'x', 'y', 'x1', 'y1', 'x2', 'y2', 'cx', 'cy', 'r',
  'rx', 'ry', 'dx', 'dy', 'd', 'points', 'pathLength', 'transform', 'opacity', 'color', 'fill', 'fill-opacity',
  'fill-rule', 'stroke', 'stroke-width', 'stroke-linecap', 'stroke-linejoin', 'stroke-miterlimit', 'stroke-dasharray',
  'stroke-dashoffset', 'stroke-opacity', 'clip-path', 'clip-rule', 'mask', 'vector-effect', 'visibility', 'display',
  'text-anchor', 'textLength', 'lengthAdjust', 'dominant-baseline', 'font-family', 'font-size', 'font-style',
  'font-weight', 'letter-spacing', 'word-spacing', 'rotate', 'gradientUnits', 'gradientTransform', 'spreadMethod',
  'fx', 'fy', 'fr', 'offset', 'stop-color', 'stop-opacity', 'clipPathUnits', 'maskUnits', 'maskContentUnits',
  'patternUnits', 'patternContentUnits', 'patternTransform', 'version',
]);

const paintServers = new Set(['fill', 'stroke', 'clip-path', 'mask']);
const xlinkNamespace = 'http://www.w3.org/1999/xlink';
const fragment = /^#[\p{L}\p{N}_.:-]+$/u;
const fragmentUrl = /^url\(\s*(#[\p{L}\p{N}_.:-]+)\s*\)$/iu;

function allowedAttribute(attribute: Attr, node: Element): boolean {
  const { localName, namespaceURI, value } = attribute;
  if (namespaceURI === xmlnsNamespace) return value === svgNamespace || value === xlinkNamespace;
  if (namespaceURI === xmlNamespace) return localName === 'lang' || localName === 'space';
  if ((!namespaceURI || namespaceURI === xlinkNamespace) && localName === 'href') {
    return ['use', 'linearGradient', 'radialGradient', 'pattern'].includes(node.localName) && fragment.test(value);
  }
  if (namespaceURI || !attributes.has(localName)) return false;
  if (paintServers.has(localName) && /url|[()\\]/iu.test(value)) {
    return fragmentUrl.test(value) || /^(?:rgb|rgba|hsl|hsla)\([-\d%.,\s]+\)$/iu.test(value);
  }
  return true;
}

export function staticPdfPresentationImage(svg: string): string | undefined {
  if (!svg || /<!DOCTYPE/iu.test(svg)) return undefined;
  const parsed = new DOMParser().parseFromString(svg, 'image/svg+xml');
  const root = parsed.documentElement;
  if (root.localName !== 'svg' || root.namespaceURI !== svgNamespace || parsed.querySelector('parsererror')) return undefined;
  const walker = parsed.createTreeWalker(parsed, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_PROCESSING_INSTRUCTION);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const candidate = node;
    if (!(candidate instanceof Element) || candidate.namespaceURI !== svgNamespace || !elements.has(candidate.localName)
      || !Array.from(candidate.attributes).every(attribute => allowedAttribute(attribute, candidate))) return undefined;
  }
  // SVG image mode is isolated from the inspector DOM. The static subset also excludes script, external references and CSS.
  return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(new XMLSerializer().serializeToString(root));
}
