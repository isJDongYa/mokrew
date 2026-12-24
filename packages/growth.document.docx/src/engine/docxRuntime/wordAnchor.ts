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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

import { wordMeasure } from './parser/wordSchemaValues.js';

export const wordAnchorWraps = new Map([
  ['wrapNone', 'none'], ['wrapSquare', 'square'], ['wrapTight', 'tight'],
  ['wrapThrough', 'through'], ['wrapTopAndBottom', 'top-bottom'],
]);
const wp14 = OOXML_NAMESPACE.word2010Drawing;
const wpFamily = new Set<string>([OOXML_NAMESPACE.wordprocessingDrawing, OOXML_NAMESPACE.strictWordprocessingDrawing]);
const text = (child: OoxmlXmlElement | undefined) => child?.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('').trim();
const integer = (token: string | undefined) => typeof token === 'string' && /^[+-]?\d+$/u.test(token) && Number.isSafeInteger(Number(token)) ? Number(token) : undefined;
const scalar = (node: OoxmlXmlElement, name: string) => integer(getOoxmlAttribute(node, '', name));
const distance = (node: OoxmlXmlElement | undefined, name: string) => wordMeasure(getOoxmlAttribute(node, '', name), 12700, {signed:true}) ?? 0;
const attr = (node: OoxmlXmlElement | undefined, name: string) => getOoxmlAttribute(node, '', name);
const on = (node: OoxmlXmlElement, name: string) => ['1', 'true', 'on'].includes(attr(node, name) ?? '');
const child = (node: OoxmlXmlElement | undefined, name: string) => node && childOoxmlElements(node, node.name.namespaceUri, name)[0];

export function isWordDrawingAnchor(node: OoxmlXmlElement) {
  return !!node && node.name.localName === 'anchor' && wpFamily.has(node.name.namespaceUri);
}

function percentage(token: string | undefined) {
  if (!token) return undefined;
  if (/^-?\d+(?:\.\d+)?%$/u.test(token)) {
    const value=Number(token.slice(0,-1));
    return Number.isFinite(value)?value:undefined;
  }
  const value=integer(token);
  return value!==undefined && value>=-2147483648 && value<=2147483647 ? value/1000 : undefined;
}

function axis(position: OoxmlXmlElement | undefined, percentName: string) {
  const relativeFrom = attr(position, 'relativeFrom');
  if (!position || !relativeFrom) return undefined;
  const align = text(child(position, 'align'));
  const offset = integer(text(child(position, 'posOffset')));
  const offsets=childOoxmlElements(position, wp14, percentName);
  const percent=offsets.length===1 ? percentage(text(offsets[0])) : undefined;
  return { relativeFrom, ...(align ? { align } : {}), ...(offset !== undefined ? { offset: offset / 12700 } : {}),
    ...(percent!==undefined && Number.isFinite(percent) ? { percent } : {}) };
}

export type StoredAnchor = {attributes: OoxmlXmlElement['attributes']; children: OoxmlXmlElement[]};
export type WordPlacement = OoxmlXmlElement & { formerAnchor?: StoredAnchor };
function relativeSize(anchor: OoxmlXmlElement, suffix: string) {
  const groups=childOoxmlElements(anchor,wp14,'sizeRel'+suffix);
  if (groups.length!==1) return;
  const container=itemAt(groups, 0), relativeFrom=attr(container,'relativeFrom');
  const sides=suffix==='H'?['leftMargin','rightMargin']:['topMargin','bottomMargin'];
  if(!['margin','page','insideMargin','outsideMargin',...sides].includes(relativeFrom ?? ''))return;
  const values=childOoxmlElements(container,wp14,suffix==='H'?'pctWidth':'pctHeight');
  if(values.length!==1)return;
  const percent=percentage(text(values[0]));
  // A zero percentage requests the fixed wp:extent fallback.
  if (relativeFrom && percent !== undefined && Number.isFinite(percent) && percent > 0) return {relativeFrom, percent};
  return undefined;
}

export function readInlineDrawingMargins(node: OoxmlXmlElement | undefined) {
  if (node?.name.localName !== 'inline' || !wpFamily.has(node.name.namespaceUri)) return {};
  const effect = child(node, 'effectExtent');
  const sides = ['left', 'top', 'right', 'bottom'];
  const margins = sides.flatMap((side,i) => {
    const key = 'dist' + 'LTRB'[i];
    return attr(node,key) === undefined ? [] : [[side,distance(node,key)] as const];
  });
  return {
    ...(margins.length ? { wrapDistances: Object.fromEntries(margins) } : {}),
    ...(effect ? { effectExtent: Object.fromEntries(sides.map((side,i) => [side,distance(effect,'ltrb'.charAt(i))])) } : {}),
  };
}

export function readWordDrawingAnchor(node: OoxmlXmlElement | undefined) {
  if (!node || !isWordDrawingAnchor(node)) return undefined;
  const wrap = childOoxmlElements(node, node.name.namespaceUri).find(item => wordAnchorWraps.has(item.name.localName));
  const outline = child(wrap, 'wrapPolygon');
  const points = outline ? childOoxmlElements(outline, outline.name.namespaceUri)
    .filter(point => ['start', 'lineTo'].includes(point.name.localName))
    .flatMap(point => {
      const x = scalar(point, 'x');
      const y = scalar(point, 'y');
      return x !== undefined && y !== undefined ? [{ x, y }] : [];
    }) : [];
  const relativeWidth = relativeSize(node, 'H');
  const relativeHeightSize = relativeSize(node, 'V');
  const simple = child(node, 'simplePos');
  const effect = child(wrap, 'effectExtent') ?? child(node, 'effectExtent');
  return {
    ...(relativeWidth ? {relativeWidth} : {}),
    ...(relativeHeightSize ? {relativeHeightSize} : {}),
    ...optionalField('horizontal', axis(child(node, 'positionH'), 'pctPosHOffset')),
    ...optionalField('vertical', axis(child(node, 'positionV'), 'pctPosVOffset')),
    ...(on(node, 'simplePos') && simple ? { simple: { x: distance(simple, 'x'), y: distance(simple, 'y') } } : {}),
    relativeHeight: scalar(node, 'relativeHeight') ?? 0,
    behindText: on(node, 'behindDoc'),
    locked: on(node, 'locked'),
    allowOverlap: !['0', 'false', 'off'].includes(attr(node, 'allowOverlap') ?? ''),
    layoutInCell: !['0', 'false', 'off'].includes(attr(node, 'layoutInCell') ?? ''),
    wrap: wrap ? wordAnchorWraps.get(wrap.name.localName) : 'none',
    side: attr(wrap, 'wrapText') ?? 'bothSides',
    distances: Object.fromEntries(['left', 'top', 'right', 'bottom'].map((name, index) => {
      const prop = 'dist' + 'LTRB'[index];
      return [name, attr(wrap, prop) !== undefined ? distance(wrap, prop) : distance(node, prop)];
    })),
    ...(effect ? { effect: Object.fromEntries(['left', 'top', 'right', 'bottom'].map((name, index) => [name, distance(effect, 'ltrb'.charAt(index))])) } : {}),
    ...(outline && points.length >= 3 ? { polygon: { points, edited: on(outline, 'edited') } } : {}),
  };
}
