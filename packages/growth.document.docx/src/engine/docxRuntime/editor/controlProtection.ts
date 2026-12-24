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
import {isDeepStrictEqual} from 'node:util';
import {OOXML_NAMESPACE} from '@mokrew/document/opc/ooxml/index';

type Node = {
  kind?:string;
  name?:{namespaceUri:string;localName:string};
  attributes?:Array<{name:{namespaceUri:string;localName:string};value:string}>;
  children?:Node[];
};
const word=new Set<string>([OOXML_NAMESPACE.wordprocessingml,OOXML_NAMESPACE.strictWordprocessingml]);
function matches(node:Node,kind:string) {
  return !!node.name && word.has(node.name.namespaceUri) && node.name.localName===kind;
}
const child=(node:Node|undefined,kind:string)=>node?.children?.find(item=>matches(item,kind));
const value=(node?:Node)=>node?.attributes?.find(a=>a.name.localName==='val' && word.has(a.name.namespaceUri))?.value;

function protectedControls(root:Node) {
  const controls: Node[] = [];
  function visit(node:Node) {
    if (matches(node,'sdt')) {
      const properties=child(node,'sdtPr');
      const lock=value(child(properties,'lock'));
      if (child(properties,'group') || lock==='contentLocked' || lock==='sdtContentLocked') {
        controls.push(node);
        return;
      }
    }
    node.children?.forEach(visit);
  }
  visit(root);
  return controls;
}

// A block control can contain an ordinary paragraph with its own ID. Generic
// paragraph, find/replace or table commands must not bypass the control gate.
export function assertProtectedControls(before:Node,after:Node) {
  const locked=protectedControls(before);
  if (locked.length && !isDeepStrictEqual(locked,protectedControls(after)))
    throw new Error('该区域只能通过内容控件操作修改。');
}
