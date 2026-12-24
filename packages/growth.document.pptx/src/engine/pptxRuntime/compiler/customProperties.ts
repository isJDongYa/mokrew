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
import { ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxScalarPropertyTypes, type PptxPropertyValue } from '../ast/customPropertyValue.js';
import { updateOoxmlPackageProperties } from '@mokrew/document/opc/ooxml/properties';
import { PPTX_CUSTOM_PROPERTIES_NODE, type PptxCustomProperty } from '../ast/customProperties.js';

type Snapshot = {
  readonly dirtyFields: Readonly<Record<string, readonly string[]>>;
  readonly presentation: { readonly package: { readonly properties: { readonly custom: readonly PptxCustomProperty[] } } };
};
type PropertyWrite = import('@mokrew/document/opc/ooxml/index').OoxmlCustomPropertyMutation;

function scalarType(type: string): type is PropertyWrite['type'] {
  return pptxScalarPropertyTypes.has(type);
}

type ValueElement = {
  kind: 'element';
  name: ReturnType<typeof ooxmlName>;
  attributes: { name: ReturnType<typeof ooxmlName>; value: string }[];
  children: (ValueElement | {kind: 'text'; value: string})[];
};
export function pptxValueElement(value: PptxPropertyValue, namespace: string, prefix: string): ValueElement {
  const attributes = (['baseType','size','lBounds','uBounds','version'] as const).flatMap(name=>
    value[name] === undefined ? [] : [{name:ooxmlName('',name,''),value:String(value[name])}]);
  const children: ValueElement['children'] = value.children?.map(child=>pptxValueElement(child,namespace,prefix))
    ?? (value.text===undefined ? [] : [{kind:'text',value:value.text}]);
  return {kind:'element',name:ooxmlName(prefix,value.type,namespace),attributes,children};
}

export function writePptxCustomProperties(entries: Map<string, Uint8Array>, ast: Snapshot) {
  const dirty = ast.dirtyFields[PPTX_CUSTOM_PROPERTIES_NODE];
  if (!dirty?.length) return;
  const active = ast.presentation.package.properties.custom;
  const names = new Set(active.map(property => property.name));
  const dirtyNames = new Set(dirty);
  const replacements = new Map<string, PropertyWrite | null>();
  for (const name of dirty) {
    if (!names.has(name)) replacements.set(name, null);
  }
  const typed = new Map<string,PptxPropertyValue>();
  for (const { name, valueType, value, propertyId, typedValue } of active) {
    if (!dirtyNames.has(name)) continue;
    if (typedValue) typed.set(name,typedValue);
    const scalar = typedValue ? typedValue.text ?? '' : value;
    if (scalar === null || typeof scalar === 'object') throw new TypeError('Missing PPTX property markup for ' + name);
    // Structured variants are written as XML by customValue. Supply the
    // companion text through the package writer's string channel.
    if (typedValue) replacements.set(name, { type: 'lpwstr', value: scalar, propertyId });
    else if (scalarType(valueType)) replacements.set(name, { type: valueType, value: scalar, propertyId });
    else throw new TypeError('Missing typed PPTX property markup for ' + name);
  }
  updateOoxmlPackageProperties(entries, { custom: replacements }, {
    allowUnnamedCustomProperties:true,
    customValue(name,namespace,prefix) {
      const item = typed.get(name);
      return item && pptxValueElement(item,namespace,prefix);
    },
  });
}
