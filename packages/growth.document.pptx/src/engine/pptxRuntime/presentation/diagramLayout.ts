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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { attribute, elementChildrenInNamespace } from './editorXmlSupport.js';

type Element = {
  name: { namespaceUri: string; localName: string };
  attributes: { name: { namespaceUri: string; localName: string }; value: string }[];
};
type Fields = Readonly<Record<string, string | undefined>>;
type LayoutTree = {
  readonly kind: string;
  readonly attributes: Fields;
  readonly children: readonly LayoutTree[];
};

// ST_ParameterVal includes xsd:string. Resolve the intended enumeration from
// the parameter key, while retaining unknown values in the source syntax.
const parameterValues = new Map<string, ReadonlySet<string>>();
function domain(keys: string, choices: string) {
  const set = new Set(choices.split(' '));
  for (const key of keys.split(' ')) parameterValues.set(key, set);
}
domain('horzAlign', 'l ctr r none');
domain('vertAlign', 't mid b none');
domain('chDir', 'horz vert');
domain('chAlign', 't b l r');
domain('secChAlign', 'none t b l r');
domain('linDir', 'fromL fromR fromT fromB');
domain('secLinDir', 'none fromL fromR fromT fromB');
domain('stElem', 'node trans');
domain('rotPath', 'none alongPath');
domain('ctrShpMap', 'none fNode');
domain('bendPt', 'beg def end');
domain('connRout', 'stra bend curve longCurve');
domain('begSty endSty', 'auto arr noArr');
domain('dim', '1D 2D cust');
domain('begPts endPts', 'auto bCtr ctr midL midR tCtr bL bR tL tR radial');
domain('nodeHorzAlign parTxLTRAlign parTxRTLAlign shpTxLTRAlignCh shpTxRTLAlignCh', 'l ctr r');
domain('nodeVertAlign txAnchorVert txAnchorVertCh', 't mid b');
domain('fallback', '1D 2D');
domain('txDir', 'fromT fromB');
domain('pyraAcctPos', 'bef aft');
domain('pyraAcctTxMar', 'step stack');
domain('txBlDir', 'horz vert');
domain('txAnchorHorz txAnchorHorzCh', 'none ctr');
domain('autoTxRot', 'none upr grav');
domain('grDir', 'tL tR bL bR');
domain('flowDir', 'row col');
domain('contDir', 'revDir sameDir');
domain('bkpt', 'endCnv bal fixed');
domain('off', 'ctr off');
domain('hierAlign', 'tL tR tCtrCh tCtrDes bL bR bCtrCh bCtrDes lT lB lCtrCh lCtrDes rT rB rCtrCh rCtrDes');

function parameter(node: Element) {
  const type: string | undefined = attribute(node as OoxmlXmlElement, 'type');
  const value: string | undefined = attribute(node as OoxmlXmlElement, 'val');
  const key = type?.trim() ?? '';
  const allowed = parameterValues.get(key);
  const token = value?.trim() ?? '';
  const choices = key === 'begPts' || key === 'endPts' ? token.split(/[\t\r\n ]+/u) : [token];
  const unknown = allowed && choices.some(item => !allowed.has(item));
  return Object.freeze({ type, value, ...(unknown ? { diagnostic: 'unknown-diagram-parameter-value' } : {}) });
}

const iteratorDefaults = { axis: 'none', ptType: 'all', hideLastTrans: 'true', st: '1', cnt: '0', step: '1' };
const ruleDefaults = { for: 'self', forName: '', ptType: 'all' };
const constraintDefaults = { ...ruleDefaults, refType: 'none', refFor: 'self', refForName: '', refPtType: 'all' };
const nested = new Set(['layoutNode', 'forEach', 'choose', 'if', 'else']);
const attributes = (node: Element): Fields => Object.freeze(Object.fromEntries(
  node.attributes.filter(item => item.name.namespaceUri === '').map(item => [item.name.localName, item.value])));
const children = (node: Element, name?: string): Element[] => elementChildrenInNamespace(node as OoxmlXmlElement, name, node.name.namespaceUri);

export function readPptxDiagramLayout(node: Element | undefined, depth = 0): LayoutTree | undefined {
  if (!node || depth > 40) return undefined;
  const kind = node.name.localName;
  const fields = attributes(node);
  const group = (name: string, tag: string, defaults: Fields) => Object.freeze(children(node, name)
    .flatMap(list => children(list, tag).map(item => Object.freeze({ ...defaults, ...attributes(item) }))));
  const algorithms = children(node, 'alg').map(algorithm => Object.freeze({
    type: attribute(algorithm as OoxmlXmlElement, 'type'),
    parameters: Object.freeze(children(algorithm, 'param').map(parameter)),
  }));
  const shapes = children(node, 'shape').map(shape => Object.freeze({
    attributes: attributes(shape), adjustments: Object.freeze(children(shape, 'adjLst')
      .flatMap(list => children(list, 'adj').map(attributes))),
  }));
  const subtree = children(node).filter(child => nested.has(child.name.localName))
    .map(child => readPptxDiagramLayout(child, depth + 1)).filter((child): child is LayoutTree => !!child);
  return Object.freeze({
    kind, name: attribute(node as OoxmlXmlElement, 'name'), attributes: fields,
    ...(kind === 'forEach' || kind === 'if' ? { iterator: Object.freeze({ ...iteratorDefaults, ...fields }) } : {}),
    presentationOf: Object.freeze(children(node, 'presOf').map(item => Object.freeze({ ...iteratorDefaults, ...attributes(item) }))),
    constraints: group('constrLst', 'constr', constraintDefaults), rules: group('ruleLst', 'rule', ruleDefaults),
    shapes: Object.freeze(shapes), algorithms: Object.freeze(algorithms), children: Object.freeze(subtree),
  });
}
