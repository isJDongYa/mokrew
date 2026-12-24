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
import { extendedType, extendedPropertiesNode, extendedVectorBase, type ExtendedValue } from '../ast/extendedProperties.js';
import { customPropertyChange } from './customPropertyValue.js';

type NodeMeta = ReturnType<typeof createNodeMeta>;
type Snapshot = {
  meta: NodeMeta;
  presentation: {
    meta: NodeMeta;
    package: {
      propertyParts: { extended?: string };
      properties: { extended: Record<string, ExtendedValue>; invalidExtendedRoot?: boolean; blockedExtendedFields?: readonly string[] };
    };
  };
  source: { parts: readonly { partPath: string }[] };
  dirtyNodeIds: readonly string[];
  dirtyFields: Readonly<Record<string, readonly string[]>>;
};

function allocate(ast: Snapshot) {
  const used = new Set(ast.source.parts.map(item => item.partPath.toLowerCase()));
  let index = 0;
  while (used.has('docprops/app' + (index || '') + '.xml')) index++;
  return 'docProps/app' + (index || '') + '.xml';
}

function mutation(name: string, command: import('../presentationTypes.js').PresentationEdit) {
  const type = extendedType(name);
  if (!type || command.remove !== undefined && typeof command.remove !== 'boolean') throw new TypeError('未知的演示文稿扩展属性。');
  if (command.remove === true) {
    if (command.value !== undefined) throw new TypeError('移除属性时不能同时指定值。');
    return;
  }
  if (type === 'blob') throw new Error('签名元数据仅允许保留或移除。');
  if (type !== command.valueType) throw new TypeError('演示文稿扩展属性值类型不匹配。');
  const value = customPropertyChange(command).mutation;
  if (!value) throw new TypeError('未提供扩展属性值。');
  if (!value.typedValue) return value.value;
  const vector = value.typedValue;
  if (vector.baseType !== extendedVectorBase(name)) throw new TypeError('扩展属性向量类型不匹配。');
  if (name === 'HeadingPairs') {
    const pairs = vector.children;
    if (!pairs || pairs.length % 2 || pairs.some((item, i) => {
      const inner = item.children?.[0];
      return !inner || (i % 2 ? inner.type !== 'i4' || Number(inner.text) < 0 : !['lpstr','lpwstr'].includes(inner.type));
    })) throw new TypeError('标题分组须提供成对的名称和非负计数。');
  }
  return vector;
}

export function editPptxExtendedProperty(ast: import('../presentationTypes.js').PresentationSnapshot, command: import('../presentationTypes.js').PresentationEdit) {
  const name = typeof command.name === 'string' ? command.name : '';
  const next = mutation(name, command);
  const pkg = ast.presentation.package, current = pkg.properties;
  if (current.invalidExtendedRoot || current.blockedExtendedFields?.includes(name)) {
    throw new Error('扩展属性宿主或原有属性结构有冲突，无法安全改写。');
  }
  if (JSON.stringify(current.extended[name]) === JSON.stringify(next)) return { ast, changed: false };
  const extended = { ...current.extended };
  if (next === undefined) delete extended[name];
  else extended[name] = next;
  const nodeId = extendedPropertiesNode;
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const propertyParts = pkg.propertyParts.extended ? pkg.propertyParts : { ...pkg.propertyParts, extended: allocate(ast) };
  return {
    ast: { ...ast, meta,
      dirtyNodeIds: [...new Set([...ast.dirtyNodeIds, nodeId])],
      dirtyFields: { ...ast.dirtyFields, [nodeId]: [...new Set([...(ast.dirtyFields[nodeId] ?? []), name])] },
      presentation: { ...ast.presentation, meta,
        package: { ...pkg, propertyParts, properties: { ...current, extended } } },
    },
    changed: true, changedNodeIds: [nodeId],
    structuralChanges: [{ kind: 'extended-property', nodeId, property: name, valueType: extendedType(name), removed: next === undefined }],
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
  };
}
