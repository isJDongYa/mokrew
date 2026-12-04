// @ts-nocheck
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

export const wordAnchorWraps = new Map([
  ['wrapNone', 'none'], ['wrapSquare', 'square'], ['wrapTight', 'tight'],
  ['wrapThrough', 'through'], ['wrapTopAndBottom', 'top-bottom'],
]);
const wp14 = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
const wpFamily = new Set([OOXML_NAMESPACE.wordprocessingDrawing, OOXML_NAMESPACE.strictWordprocessingDrawing]);
const text = child => child?.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('').trim();
const integer = token => typeof token === 'string' && /^[+-]?\d+$/u.test(token) && Number.isSafeInteger(Number(token)) ? Number(token) : undefined;
const scalar = (node, name) => integer(getOoxmlAttribute(node, '', name));
const distance = (node, name) => (scalar(node, name) ?? 0) / 12700;
const attr = (node, name) => getOoxmlAttribute(node, '', name);
const on = (node, name) => ['1', 'true', 'on'].includes(attr(node, name));
const child = (node, name) => node && childOoxmlElements(node, node.name.namespaceUri, name)[0];

export function isWordDrawingAnchor(node) {
  return !!node && node.name.localName === 'anchor' && wpFamily.has(node.name.namespaceUri);
}

function axis(position, percentName) {
  const relativeFrom = attr(position, 'relativeFrom');
  if (!relativeFrom) return undefined;
  const align = text(child(position, 'align'));
  const offset = integer(text(child(position, 'posOffset')));
  const token = text(childOoxmlElements(position, wp14, percentName)[0]);
  const percent = token?.endsWith('%') ? Number(token.slice(0, -1)) : (integer(token) ?? Number.NaN) / 1000;
  return { relativeFrom, ...(align ? { align } : {}), ...(offset !== undefined ? { offset: offset / 12700 } : {}),
    ...(Number.isFinite(percent) ? { percent } : {}) };
}

export function readWordDrawingAnchor(node) {
  if (!isWordDrawingAnchor(node)) return undefined;
  const wrap = childOoxmlElements(node, node.name.namespaceUri).find(item => wordAnchorWraps.has(item.name.localName));
  const outline = child(wrap, 'wrapPolygon');
  const points = outline ? childOoxmlElements(outline, outline.name.namespaceUri)
    .filter(point => ['start', 'lineTo'].includes(point.name.localName))
    .flatMap(point => {
      const x = scalar(point, 'x');
      const y = scalar(point, 'y');
      return x !== undefined && y !== undefined ? [{ x, y }] : [];
    }) : [];
  const simple = child(node, 'simplePos');
  const effect = child(wrap, 'effectExtent') ?? child(node, 'effectExtent');
  return {
    horizontal: axis(child(node, 'positionH'), 'pctPosHOffset'),
    vertical: axis(child(node, 'positionV'), 'pctPosVOffset'),
    ...(on(node, 'simplePos') && simple ? { simple: { x: distance(simple, 'x'), y: distance(simple, 'y') } } : {}),
    relativeHeight: scalar(node, 'relativeHeight') ?? 0,
    behindText: on(node, 'behindDoc'),
    locked: on(node, 'locked'),
    allowOverlap: !['0', 'false', 'off'].includes(attr(node, 'allowOverlap')),
    layoutInCell: !['0', 'false', 'off'].includes(attr(node, 'layoutInCell')),
    wrap: wrap ? wordAnchorWraps.get(wrap.name.localName) : 'none',
    side: attr(wrap, 'wrapText') ?? 'bothSides',
    distances: Object.fromEntries(['left', 'top', 'right', 'bottom'].map((name, index) => {
      const prop = 'dist' + 'LTRB'[index];
      return [name, attr(wrap, prop) !== undefined ? distance(wrap, prop) : distance(node, prop)];
    })),
    ...(effect ? { effect: Object.fromEntries(['left', 'top', 'right', 'bottom'].map((name, index) => [name, distance(effect, 'ltrb'[index])])) } : {}),
    ...(points.length >= 3 ? { polygon: { points, edited: on(outline, 'edited') } } : {}),
  };
}
