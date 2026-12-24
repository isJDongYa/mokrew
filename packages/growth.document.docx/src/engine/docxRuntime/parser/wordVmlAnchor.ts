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
import { OOXML_NAMESPACE as ns, childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

type Node = Parameters<typeof childOoxmlElements>[0];
type Measure = (input?: string) => number | undefined;
type Side = 'left' | 'top' | 'right' | 'bottom';

const knownWraps = new Map([
  ['square','square'], ['tight','tight'], ['through','through'],
  ['topandbottom','top-bottom'], ['top-and-bottom','top-bottom'], ['top-bottom','top-bottom'], ['none','none'],
]);
const horizontal = new Map([
  ['char','character'], ['character','character'], ['text','column'], ['column','column'], ['margin','margin'], ['page','page'],
  ['left-margin','leftMargin'], ['right-margin','rightMargin'],
  ['inner-margin-area','inner-margin-area'], ['outer-margin-area','outer-margin-area'],
]);
const vertical = new Map([
  ['text','paragraph'], ['paragraph','paragraph'], ['line','line'], ['margin','margin'], ['page','page'],
  ['top-margin','topMargin'], ['bottom-margin','bottomMargin'],
  ['inner-margin-area','insideMargin'], ['outer-margin-area','outsideMargin'],
]);
const xAlign = new Set(['left','center','right','inside','outside']);
const yAlign = new Set(['top','center','bottom','inside','outside']);
const quadrants: readonly Side[] = ['left','top','right','bottom'];
const attr = (node: Node | undefined, key: string, namespace = ''): string | undefined => getOoxmlAttribute(node, namespace, key);
const int = (value?: string) => value && /^[+-]?\d+$/u.test(value) && Number.isSafeInteger(Number(value)) ? Number(value) : undefined;
const enabled = (value?: string) => value === undefined || !['0','f','false','off','no'].includes(value.toLowerCase());

// Keep authored border lengths as decimal strings. The legacy schema uses
// positiveInteger with no upper bound. A missing edge is distinct from an
// explicit type of "none", and each edge can use its own Office color.
export function readWordVmlBorders(shape:Node) {
  const edges=quadrants.flatMap(side=>{
    const name='border'+side;
    const color=attr(shape,name+'color',ns.officeVml);
    const nodes:Node[]=childOoxmlElements(shape,ns.wordVml,name);
    return nodes.map(node=>{
      const type=attr(node,'type'),width=attr(node,'width'),shadow=attr(node,'shadow');
      return {
        side,
        ...(type!==undefined?{type}:{}),
        ...(width!==undefined&&/^\+?0*[1-9]\d*$/u.test(width.trim())?{width}:{}),
        ...(shadow==='t'||shadow==='true'?{shadow:true}:shadow==='f'||shadow==='false'?{shadow:false}:{}),
        ...(color!==undefined?{color}:{}),
      };
    });
  });
  return edges.length?edges:undefined;
}

export function wordVmlWrap(shape: Node, style: ReadonlyMap<string,string>) {
  const node = childOoxmlElements(shape, ns.wordVml, 'wrap')[0];
  const type = attr(node,'type') ?? style.get('mso-wrap-mode');
  return { node, wrap: type ? knownWraps.get(type.toLowerCase()) : undefined };
}

export function readWordVmlAnchor(shape: Node, style: ReadonlyMap<string,string>, measure: Measure) {
  const { node,wrap } = wordVmlWrap(shape,style);
  const H = style.get('mso-position-horizontal-relative') ?? attr(node,'anchorx') ?? 'text';
  const V = style.get('mso-position-vertical-relative') ?? attr(node,'anchory') ?? 'text';
  const axis = (direction: 'horizontal' | 'vertical', relativeFrom: string, offset: number | undefined,
    percent: number | undefined, choices: ReadonlySet<string>) => {
    const align = style.get('mso-position-' + direction)?.toLowerCase();
    if (align && choices.has(align)) return { relativeFrom, align };
    if (!offset && percent !== undefined && !['character','column','paragraph','line'].includes(relativeFrom))
      return { relativeFrom, percent: percent / 10 };
    return { relativeFrom, offset: offset ?? 0 };
  };
  const z = int(style.get('z-index')) ?? 0;
  const edge = attr(node,'side')?.toLowerCase();
  const sides = edge && ['left','right','largest'].includes(edge) ? edge : 'bothSides';
  const coords = (attr(shape,'wrapcoords') ?? '').trim().split(/[\s,]+/u).map(Number);
  const dims = (attr(shape,'coordsize') ?? '21600,21600').split(/[\s,]+/u).map(Number);
  const origin = (attr(shape,'coordorigin') ?? '0,0').split(/[\s,]+/u).map(Number);
  const points: { x: number; y: number }[] = [];
  if (coords.length >= 6 && coords.length % 2 === 0 && coords.every(Number.isFinite)
    && dims.length === 2 && dims.every(value=>Number.isFinite(value) && value>0) && origin.length===2 && origin.every(Number.isFinite)) {
    for (let index=0; index<coords.length; index+=2) {
      const x=(itemAt(coords, index) - itemAt(origin, 0)) * 21600 / itemAt(dims, 0);
      const y=(itemAt(coords, index+1) - itemAt(origin, 1)) * 21600 / itemAt(dims, 1);
      if (Number.isFinite(x) && Number.isFinite(y)) points.push({ x,y });
    }
  }
  return {
    horizontal:axis('horizontal', horizontal.get(H.toLowerCase()) ?? 'column',
      measure(style.get('margin-left') ?? style.get('left')),int(style.get('mso-left-percent')),xAlign),
    vertical:axis('vertical', vertical.get(V.toLowerCase()) ?? 'paragraph',
      measure(style.get('margin-top') ?? style.get('top')),int(style.get('mso-top-percent')),yAlign),
    relativeHeight:z,
    behindText:z < 0,
    locked:childOoxmlElements(shape,ns.wordVml,undefined).some((item: { name: { localName: string } }) => item.name.localName.toLowerCase() === 'anchorlock'),
    allowOverlap:enabled(attr(shape,'allowoverlap',ns.officeVml)),
    layoutInCell:enabled(attr(shape,'allowincell',ns.officeVml)),
    wrap:wrap ?? 'none',
    side:sides,
    distances:Object.fromEntries(quadrants.map(side=>[side,Math.max(0, measure(style.get('mso-wrap-distance-' + side)) ?? 0)])),
    ...(points.length>=3 ? { polygon:{ points,edited:style.has('mso-wrap-edited') && enabled(style.get('mso-wrap-edited')) } } : {}),
  };
}
