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
import { childOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { extendedNamespaces, extendedType, type ExtendedValue } from '../ast/extendedProperties.js';
import { parsePptxPropertyValue } from './customPropertyValue.js';

type Element = Parameters<typeof parsePptxPropertyValue>[0];

export function readPptxExtendedProperties(root: Element, conformance: keyof typeof extendedNamespaces) {
  const uri = extendedNamespaces[conformance];
  const variant = uri.slice(0, uri.lastIndexOf('/') + 1) + 'docPropsVTypes';
  const extended: Record<string, ExtendedValue> = {};
  const blocked = new Set<string>();
  const validRoot = root?.name.localName === 'Properties' && root.name.namespaceUri === uri;
  if (validRoot) for (const node of childOoxmlElements(root, uri, undefined) as Element[]) {
    const name = node.name.localName;
    const type = extendedType(name);
    if (!type) continue;
    if (Object.hasOwn(extended, name)) blocked.add(name);
    const children = childOoxmlElements(node, undefined, undefined) as Element[];
    if (type === 'vector' || type === 'blob') {
      const [first] = children;
      if (children.length !== 1 || !first || first.name.namespaceUri !== variant || first.name.localName !== type) {
        blocked.add(name);
        continue;
      }
      // A signature blob is inert metadata. Do not put its contents in a projection.
      extended[name] = type === 'blob' ? { type } : parsePptxPropertyValue(first);
      continue;
    }
    if (children.length) blocked.add(name);
    const text = node.children.filter(n => n.kind === 'text' || n.kind === 'cdata').map(n => n.value).join('');
    extended[name] = type === 'i4' && Number.isInteger(Number(text)) ? Number(text)
      : type === 'bool' && /^(?:true|false|1|0)$/u.test(text.trim()) ? ['true', '1'].includes(text.trim()) : text;
  }
  return { extended, ...(validRoot ? {} : { invalidExtendedRoot: true }),
    ...(blocked.size ? { blockedExtendedFields: [...blocked] } : {}) };
}
