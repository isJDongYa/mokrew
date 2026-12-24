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
import type { SlideBaseRecord } from '../ast/slideBaseMonikers.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

const pc = OOXML_NAMESPACE.powerpoint2013Command;
const p = OOXML_NAMESPACE.presentationml;
type Node = { kind: string; name: { namespaceUri: string; localName: string }; children: readonly Node[]; value?: string };
const elements = (node: Node) => node.children.filter(item => item.kind === 'element');
const hasText = (node: Node) => node.children.some(item => item.kind === 'text' && item.value?.trim());

function number(node: Node, key: string, min = 0, max = 0xffffffff) {
  const raw = getOoxmlAttribute(node, '', key)?.trim();
  if (key === 'cId' && raw === undefined) return;
  const value = Number(raw);
  return raw && /^(?:\+?\d+|-0+)$/u.test(raw) && value >= min && value <= max ? Math.abs(value) : NaN;
}

// MS-PPTX §2.12.3.15 uses ABNF, not just the schema's open sequence.
// Keep invalid historical references visible without resolving by position.
function parseList(list: Node, host: string): SlideBaseRecord {
  const items = elements(list);
  const sequence = items.map(node => node.name.namespaceUri === pc ? node.name.localName : 'foreign');
  const [doc, owner, layout] = items;
  const order = sequence.join('/');
  const kind = order === 'docMk/sldMk' ? 'slide' : order === 'docMk/sldMasterMk' ? 'master'
    : order === 'docMk/sldMasterMk/sldLayoutMk' ? 'layout' : 'invalid';
  if (!doc || !owner || kind === 'invalid') return { host, sequence, kind: 'invalid', issue: 'invalid-order' };
  if (hasText(list) || items.some(node => elements(node).length || hasText(node))) {
    return { host, sequence, kind: 'invalid', issue: 'invalid-content' };
  }
  const primary = kind === 'slide' ? number(owner, 'sldId', 256, 0x7fffffff) : number(owner, 'sldId', 0x80000000);
  const secondary = layout && number(layout, 'sldId', 0x80000000);
  const creationId = number(layout ?? owner, 'cId');
  const masterCreationId = layout && number(owner, 'cId');
  if ([primary, secondary, creationId, masterCreationId].some(Number.isNaN)) {
    return { host, sequence, kind: 'invalid', issue: 'invalid-id' };
  }
  return { host, sequence, kind, target: {
    ...(kind === 'slide' ? { slideId: String(primary) } : { masterId: String(primary) }),
    ...(secondary === undefined ? {} : { slideLayoutId: String(secondary) }),
    ...(masterCreationId === undefined ? {} : { masterCreationId }),
    ...(creationId === undefined ? {} : { creationId }),
  } };
}

// Stay within the registered changes part. Only take direct children of a
// change's extension slot. Nested opaque vendor payloads are not commands.
export function slideBaseMonikers(lists: readonly Node[]) {
  const records: SlideBaseRecord[] = [];
  const scan = (parent: Node, path: string) => {
    for (const [i, node] of elements(parent).entries()) {
      const { namespaceUri, localName } = node.name;
      const host = path + '/' + localName + '/' + i;
      if (namespaceUri === pc && localName.endsWith('Chg')) scan(node, host);
      else if ((namespaceUri === p || namespaceUri === pc) && localName === 'extLst') {
        for (const [j, ext] of elements(node).entries()) {
          if (ext.name.localName !== 'ext' || ext.name.namespaceUri !== p) continue;
          for (const [k, list] of elements(ext).entries()) {
            if (list.name.namespaceUri === pc && list.name.localName === 'sldBaseMkLst') {
              records.push(parseList(list, host + '/' + j + '/' + k));
            }
          }
        }
      }
    }
  };
  lists.forEach((list, i) => scan(list, 'list/' + i));
  return records.length ? { slideBaseMonikers: records } : {};
}
