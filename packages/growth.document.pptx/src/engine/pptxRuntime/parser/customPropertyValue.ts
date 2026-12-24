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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { OoxmlPackageModel } from '@mokrew/document/opc/ooxml/index';
import {
  pptxScalarPropertyTypes, pptxVariantNamespaces, propertyScalar, type PptxPropertyValue,
} from '../ast/customPropertyValue.js';

type Element = {
  name: { namespaceUri: string; localName: string };
  children: { kind: string; value?: string }[];
};
const elements = (node: Element, namespace?: string, name?: string) =>
  childOoxmlElements(node, namespace, name) as Element[];

export function parsePptxPropertyValue(node: Element): PptxPropertyValue {
  const {localName:type,namespaceUri} = node.name;
  const attr = (name:string) => getOoxmlAttribute(node,'',name) as string | undefined;
  const optional = (name:string) => attr(name)===undefined ? {} : {[name]:attr(name)};
  const numeric = (name:string) => attr(name)===undefined ? {} : {[name]:Number(attr(name))};
  if (type==='vector' || type==='array' || type==='variant') {
    const children = Object.freeze(elements(node,namespaceUri).map(parsePptxPropertyValue));
    return Object.freeze({type,...optional('baseType'),...numeric('size'),...numeric('lBounds'),...numeric('uBounds'),children});
  }
  if (type==='empty' || type==='null') return Object.freeze({type});
  const text = node.children.filter(c=>c.kind==='text' || c.kind==='cdata').map(c=>c.value).join('');
  return Object.freeze({type,text,...optional('version')});
}

// The generic package reader exposes a scalar compatibility view. Layer the
// actual typed structure onto PPTX only, before a number can lose precision.
export function pptxPackageProperties<T extends Pick<OoxmlPackageModel['properties'], 'custom'>>(
  properties: T, readRoot: () => Element | undefined,
) {
  if (!properties.custom.some(item=>!pptxScalarPropertyTypes.has(item.valueType))) return properties;
  const root = readRoot();
  if (!root) return properties;
  const source = elements(root,root.name.namespaceUri,'property');
  const byId = new Map(source.map(item=>[Number(getOoxmlAttribute(item,'','pid')),item]));
  const custom = properties.custom.map(property=>{
    if (pptxScalarPropertyTypes.has(property.valueType)) return property;
    const item = byId.get(property.propertyId);
    if (!item || (getOoxmlAttribute(item,'','name') ?? '')!==property.name) return property;
    const [node] = elements(item);
    if (!node || !pptxVariantNamespaces.has(node.name.namespaceUri) || node.name.localName!==property.valueType) return property;
    const typedValue = parsePptxPropertyValue(node);
    return Object.freeze({...property,value:propertyScalar(typedValue),typedValue});
  });
  return Object.freeze({...properties,custom:Object.freeze(custom)});
}
