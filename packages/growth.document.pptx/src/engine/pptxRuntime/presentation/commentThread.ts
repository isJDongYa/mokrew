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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Element = { name: {namespaceUri:string} };
type CommentThread = Readonly<{
  timeZoneBias?: number;
  parent?: Readonly<{authorId:number; index:number}>;
  malformed?: true;
}>;
const threadingUri = '{C676402C-5697-4E1C-873F-D02D1690AC5C}';
const children = (node: Element, namespace: string, name: string) =>
  childOoxmlElements(node, namespace, name);

function integer(node: Element, key: string, signed = false) {
  const value = getOoxmlAttribute(node,'',key)?.trim();
  if (!value || !/^[+-]?\d+$/u.test(value)) return;
  const number = Number(value);
  if (signed ? number >= -2147483648 && number <= 2147483647 : number >= 0 && number <= 4294967295) return number;
  return undefined;
}

// Keep the original extension as authored. The parent is an (author, idx)
// pair, not the first comment that happens to have the requested index.
export function readPptxLegacyThread(comment: Element): CommentThread | undefined {
  const pml = comment.name.namespaceUri;
  const hosts = children(comment,pml,'extLst').flatMap(list=>children(list,pml,'ext'))
    .filter(ext=>getOoxmlAttribute(ext,'','uri')?.toUpperCase()===threadingUri);
  if (!hosts.length) return;
  const damaged = Object.freeze({malformed:true as const});
  const records = hosts.flatMap(ext=>children(ext,ns.powerpoint2012,'threadingInfo'));
  const record = records[0];
  if (hosts.length!==1 || records.length!==1 || !record) return damaged;
  const bias = integer(record,'timeZoneBias',true);
  if (bias===undefined && getOoxmlAttribute(record,'','timeZoneBias')!==undefined) return damaged;
  const parents = children(record,ns.powerpoint2012,'parentCm');
  if (parents.length>1) return damaged;
  const timing = bias===undefined ? {} : { timeZoneBias:bias };
  const parent = parents[0];
  if (!parent) return Object.freeze(timing);
  const authorId = integer(parent,'authorId'), index = integer(parent,'idx');
  if (authorId===undefined || index===undefined) return damaged;
  return Object.freeze({ ...timing, parent:Object.freeze({authorId,index}) });
}
