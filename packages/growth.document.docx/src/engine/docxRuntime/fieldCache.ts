import { createHash } from 'node:crypto';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

// Only explicitly supplied sources are hashed. Loading a document never
// tests a filesystem path or claims that the cached result is still fresh.
export const cacheNamespace='urn:mokrew:word:field-cache:1';
export function fieldSourceStamp(bytes:Uint8Array,sourceName:string){
  return {
    digest:createHash('sha256').update(bytes).digest('hex'),
    encoding:/\.(txt|csv|tsv)$/iu.test(sourceName)?'utf-8':'binary',
  };
}
export function readFieldStamp(node: Parameters<typeof getOoxmlAttribute>[0]){
  const get=(key:string)=>String(getOoxmlAttribute(node,cacheNamespace,key)??'');
  const sha256=get('digest'),updatedAt=get('updatedAt'),encoding=get('encoding');
  if(!/^[a-f0-9]{64}$/u.test(sha256)||!['utf-8','binary'].includes(encoding)||
      !/^\d{4}-\d{2}-\d{2}T[\d:.]+Z$/u.test(updatedAt)||!Number.isFinite(Date.parse(updatedAt)))
    return {source:'not-checked',lastRefresh:'unknown'};
  return {source:'not-checked',lastRefresh:updatedAt,sha256,encoding};
}
