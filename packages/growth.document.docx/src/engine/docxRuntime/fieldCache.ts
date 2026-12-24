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
import { createHash } from 'node:crypto';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

// Only explicitly supplied sources are hashed. Loading a document never
// tests a filesystem path or claims that the cached result is still fresh.
export const cacheNamespace='urn:mokrew:word:field-cache:1';
// The picker pins the bytes it inspected and the field it offered. A
// direct caller already providing its own snapshot can also pin either.
export function fieldSourceStamp(bytes:Uint8Array,sourceName:string,
    request?:{sourceSha256?:unknown;expectedInstruction?:unknown},instruction?:string){
  if (request?.expectedInstruction !== undefined && request.expectedInstruction !== instruction)
    throw new Error('域的来源或条件已更改，请重新选择要刷新的域');
  const digest=createHash('sha256').update(bytes).digest('hex');
  if (request?.sourceSha256 !== undefined && request.sourceSha256 !== digest)
    throw new Error('源文件版本已变化，请重新选择文件');
  let encoding = /\.(txt|csv|tsv)$/iu.test(sourceName) ? 'utf-8' : 'binary';
  if (/\.(csv|tsv)$/iu.test(sourceName)) {
    if (bytes[0] === 0xff && bytes[1] === 0xfe) encoding = 'utf-16le';
    if (bytes[0] === 0xfe && bytes[1] === 0xff) encoding = 'utf-16be';
  }
  return { digest, encoding };
}
export function readFieldStamp(node: OoxmlXmlElement | undefined){
  const get=(key:string)=>String(getOoxmlAttribute(node,cacheNamespace,key)??'');
  const sha256=get('digest'),updatedAt=get('updatedAt'),encoding=get('encoding');
  if(!/^[a-f0-9]{64}$/u.test(sha256)||!['utf-8','utf-16le','utf-16be','binary'].includes(encoding)||
      !/^\d{4}-\d{2}-\d{2}T[\d:.]+Z$/u.test(updatedAt)||!Number.isFinite(Date.parse(updatedAt)))
    return {source:'not-checked',lastRefresh:'unknown'};
  return {source:'not-checked',lastRefresh:updatedAt,sha256,encoding};
}
