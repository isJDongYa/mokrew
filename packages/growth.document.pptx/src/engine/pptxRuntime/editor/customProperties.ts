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
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { CUSTOM_PROPERTY_FORMAT_ID } from '@mokrew/document/opc/ooxml/properties';
import { pptxScalarPropertyTypes } from '../ast/customPropertyValue.js';
import { customPropertyChange } from './customPropertyValue.js';
import { PPTX_CUSTOM_PROPERTIES_NODE, type PptxCustomProperty } from '../ast/customProperties.js';

type NodeMeta = ReturnType<typeof createNodeMeta>;
type CustomPropertyDocument = {
  readonly meta: NodeMeta;
  readonly presentation: {
    readonly meta: NodeMeta;
    readonly package: { readonly properties: { readonly custom: readonly PptxCustomProperty[] } };
  };
  readonly dirtyNodeIds: readonly string[];
  readonly dirtyFields: Readonly<Record<string, readonly string[]>>;
  readonly customPropertyIdHighWater?: number;
};

// Keep legacy scalar receipts intact. Structured values may contain embedded
// files, including through several levels of variant, vector and array.
function propertyReceipt(item?: PptxCustomProperty) {
  if (!item || pptxScalarPropertyTypes.has(item.valueType)) return item;
  const {name, propertyId, formatId, valueType} = item;
  return Object.freeze({name, propertyId, formatId, valueType});
}

export function editPptxCustomProperty<Doc extends CustomPropertyDocument>(ast: Doc, command: import('../presentationTypes.js').PresentationEdit, recovering = false) {
  const { name, mutation } = customPropertyChange(command);
  const documentPackage = ast.presentation.package;
  const previousProperties = documentPackage.properties.custom;
  const index = previousProperties.findIndex(property => property.name === name);
  const previous = previousProperties[index];
  if (command.createOnly !== undefined && typeof command.createOnly !== 'boolean') {
    throw new TypeError('PPTX createOnly must be boolean');
  }
  if (command.createOnly && previous) throw new Error('已存在同名自定义属性，请选择现有属性后修改。');
  if (command.expectedPropertyId !== undefined && previous?.propertyId !== command.expectedPropertyId ||
      command.expectedValueType !== undefined && previous?.valueType !== command.expectedValueType) {
    throw new Error('自定义属性身份或类型已变化，请重新读取。');
  }
  // Pre-existing history allowed type changes by name. Only trusted replay
  // may recover one without the newly required previous type.
  if (!recovering && previous && mutation && previous.valueType !== mutation.type && command.expectedValueType !== previous.valueType) {
    throw new Error('同名自定义属性类型冲突，变更类型时须指定 expectedValueType。');
  }
  if (mutation === null ? !previous : previous?.valueType === mutation.type && previous.value === mutation.value
      && JSON.stringify(previous.typedValue) === JSON.stringify(mutation.typedValue)) {
    return undefined;
  }
  let lastPropertyId = ast.customPropertyIdHighWater
    ?? previousProperties.reduce((highest, property) => Math.max(highest, property.propertyId), 1);
  if (mutation && !previous && ++lastPropertyId > 2_147_483_647) {
    throw new RangeError('PPTX custom property ID space is exhausted');
  }

  const nextProperty = mutation && Object.freeze({
    name,
    propertyId: previous?.propertyId ?? lastPropertyId,
    formatId: previous?.formatId ?? CUSTOM_PROPERTY_FORMAT_ID,
    valueType: mutation.type,
    value: mutation.value,
    ...(mutation.typedValue ? {typedValue:mutation.typedValue} : {}),
  });
  const custom = [...previousProperties];
  if (previous) custom.splice(index, 1, ...(nextProperty ? [nextProperty] : []));
  else if (nextProperty) custom.push(nextProperty);

  const nodeId = PPTX_CUSTOM_PROPERTIES_NODE;
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const nextAst = Object.freeze({
    ...ast,
    meta,
    customPropertyIdHighWater: lastPropertyId,
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    dirtyFields: Object.freeze({
      ...ast.dirtyFields,
      [nodeId]: Object.freeze([...new Set([...(ast.dirtyFields[nodeId] ?? []), name])]),
    }),
    presentation: Object.freeze({
      ...ast.presentation,
      meta,
      package: Object.freeze({
        ...documentPackage,
        properties: Object.freeze({ ...documentPackage.properties, custom: Object.freeze(custom) }),
      }),
    }),
  });
  return Object.freeze({
    ast: nextAst,
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId, property: name, before: propertyReceipt(previous), after: propertyReceipt(nextProperty ?? undefined),
    })]),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}
