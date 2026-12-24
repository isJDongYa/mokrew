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
import { posix } from 'node:path';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { resolveOoxmlInternalRelationshipTarget } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, ooxmlName, parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { customXmlNamespaces, withPptxCustomXml, type CustomXmlItem } from '../ast/customXml.js';

type Package = Parameters<typeof withPptxCustomXml>[0];
type Part = { syntax?: ReturnType<typeof parseOoxmlXml> };

// Manifest and schema paths are inside schemaLibrary, not the .rels part.
// Rebind only a local document that actually participates in this import.
export function importCustomXml<T extends Package>(pkg: T, donor: Package, conformance: keyof typeof customXmlNamespaces,
  paths: ReadonlyMap<string,string>, parts: ReadonlyMap<string,Part>, source: ReadonlyMap<string,Uint8Array>) {
  if (!donor.customXml?.length) return pkg;
  const seen = new Set((pkg.customXml ?? []).map(item => item.itemId?.toLowerCase()).filter(Boolean));
  const additions: CustomXmlItem[] = [];
  for (const item of donor.customXml) {
    const partPath = paths.get(item.partPath);
    const part = partPath && parts.get(partPath);
    if (!part || !partPath) continue;
    const owners = item.owners.map(owner => paths.get(owner)).filter(path => path !== undefined).sort();
    if (!owners.length) continue;
    if (item.invalidProperties) throw new Error('无法导入源文稿中的自定义 XML 属性。');
    if (item.itemId) {
      const id = item.itemId.toLowerCase();
      // Replacing a data-store ID without knowing every binding is unsafe.
      // Refuse atomically, before publishing slides or allocating live IDs.
      if (seen.has(id)) throw new Error('自定义 XML 数据项 ID 冲突，未导入幻灯片。');
      seen.add(id);
    }
    const moved: CustomXmlItem = { ...item, partPath, owners };
    if (item.propertiesPart) {
      const propertiesPart = paths.get(item.propertiesPart);
      if (!propertiesPart) throw new Error('缺少导入数据的自定义 XML 属性部件。');
      moved.propertiesPart = propertiesPart;
    }
    if (item.library?.length) {
      const uri = customXmlNamespaces[conformance].schemaLibrary;
      const document = part.syntax ?? parseOoxmlXml(readArchiveText(source,item.partPath),item.partPath);
      const [root] = childOoxmlElements(document,uri,'schemaLibrary');
      if (!root) throw new Error('找不到自定义 XML 架构库。');
      const nodes = childOoxmlElements(root,uri,'schema');
      moved.library = item.library.map((schema,i) => {
        const row = { ...schema };
        for (const name of ['manifestLocation','schemaLocation'] as const) {
          const value = schema[name];
          if (!value || /^(?:[a-z][a-z0-9+.\-]*:|\/\/|#)/iu.test(value)) continue;
          const resolved = resolveOoxmlInternalRelationshipTarget(item.partPath,value);
          const key = itemAt(resolved.split(/[?#]/u,1), 0);
          if (!source.has(key)) continue;
          const replacement = paths.get(key);
          if (!replacement) throw new Error('导入的 XML 架构库依赖未随页复制，无法安全重建引用。');
          const next = (value.startsWith('/') ? '/'+replacement : posix.relative(posix.dirname(partPath),replacement)) + resolved.slice(key.length);
          const node = itemAt(nodes, i);
          const attr = node.attributes.find(field => field.name.localName === name && field.name.namespaceUri === uri);
          if (!attr) throw new Error('找不到自定义 XML 架构引用。');
          setOoxmlAttribute(node,ooxmlName(attr.name.prefix,name,uri),next);
          row[name] = next;
          part.syntax = document;
        }
        return row;
      });
    }
    additions.push(moved);
  }
  return additions.length ? withPptxCustomXml(pkg,[...pkg.customXml ?? [],...additions]) : pkg;
}
