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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import {findOoxmlElements, getOoxmlAttribute, setOoxmlAttribute, OOXML_NAMESPACE} from '@mokrew/document/opc/ooxml/index';
import {originalDocxXmlPartBytes, type DocxXmlPart} from './ast/xmlPart.js';
import {wordControlBinding} from './wordControlBinding.js';

export const bindingChecksumNamespace='http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash';
type Name={namespaceUri:string;localName:string};
type Xml={name:Name;attributes:{name:Name;value:string}[]};
type Store={storeItemId?:string;customXmlPartPath?:string;storeItemChecksum?:string;checksumStatus?:string;checksumEncoding?:string};
export type BindingControl={sourcePartPath?:string;dataBinding?:Store};

// MS-OSHARED §2.4.3 uses a non-reflected 0xAF polynomial, independent of
// the ZIP CRC. Derive the caller's initial value and byte order only when
// the original uncompressed part verifies against the stored attribute.
function checksum(bytes:Uint8Array,start:number) {
  let crc=start;
  for(const b of bytes){
    crc^=b<<24;
    for(let k=0;k<8;k++)crc=(crc<<1)^(crc<0?0xaf:0);
  }
  return crc>>>0;
}
function encodings(bytes:Uint8Array) {
  const values=new Map<string,string>();
  const data=Buffer.alloc(4);
  for(const start of [0,0xffffffff]){
    const sum=checksum(bytes,start);
    data.writeUInt32LE(sum);values.set('le:'+start,data.toString('base64'));
    data.writeUInt32BE(sum);values.set('be:'+start,data.toString('base64'));
  }
  return values;
}

// The value describes the encoded bytes of one immutable XML tree. A draft
// has no value until the compiler has accepted the entire edit batch.
type Checksums=ReturnType<typeof encodings>;
const encoded=new WeakMap<DocxXmlPart['tree'],Checksums>();
function checksums(part?:DocxXmlPart) {
  if(!part)return;
  const known=encoded.get(part.tree);
  if(known)return known;
  const bytes=originalDocxXmlPartBytes(part);
  if(!bytes)return;
  const values=encodings(bytes);
  encoded.set(part.tree,values);
  return values;
}

function matchingEncodings(values:Checksums|undefined,mark:string) {
  return values ? [...values].filter(([,value])=>value===mark.trim()) : [];
}

export function checkStoreChecksums(controls:BindingControl[],readPart:(path:string)=>DocxXmlPart|undefined) {
  for(const {dataBinding} of controls){
    const bound=dataBinding;
    if(bound?.storeItemChecksum===undefined)continue;
    const path=bound.customXmlPartPath;
    bound.checksumStatus='unavailable';
    if(!path)continue;
    const values=checksums(readPart(path));
    if(!values)continue;
    const valid=matchingEncodings(values,bound.storeItemChecksum);
    bound.checksumStatus=valid.length?'match':'mismatch';
    if(valid.length===1)bound.checksumEncoding=itemAt(valid, 0)[0];
  }
}

type Updated={readPart:(path:string)=>DocxXmlPart['tree'];write:(path:string,tree:DocxXmlPart['tree'])=>void};
type Compilation={bytes:Uint8Array; before?:DocxXmlPart; incremental?:DocxXmlPart};
export function refreshStoreChecksums(controls:readonly BindingControl[]|undefined,changed:(path:string)=>Compilation|undefined,edits:Updated){
  const compiled=new Map<string,{before:Checksums|undefined;after:Checksums}>();
  const byPart=new Map<string,Map<string,string|undefined>>();
  for(const {dataBinding,sourcePartPath} of controls??[]){
    const bound=dataBinding;
    if(!sourcePartPath||bound?.storeItemChecksum===undefined || !bound.customXmlPartPath || !bound.storeItemId)continue;
    const path=bound.customXmlPartPath;
    let values=compiled.get(path);
    if(!values){
      const result=changed(path);
      if(!result)continue;
      values={before:checksums(result.before),after:encodings(result.bytes)};
      compiled.set(path,values);
      // Full compilation may normalize the XML. Never bind that alternate
      // byte representation to the live incremental tree.
      if(result.incremental)encoded.set(result.incremental.tree,values.after);
    }
    const valid=matchingEncodings(values.before,bound.storeItemChecksum);
    const next=valid.length===1 ? values.after.get(itemAt(valid, 0)[0]) : undefined;
    if(next===bound.storeItemChecksum)continue;
    const updates=byPart.get(sourcePartPath)??new Map<string,string|undefined>();
    updates.set(bound.storeItemId.toUpperCase()+':'+bound.storeItemChecksum,next);
    byPart.set(sourcePartPath,updates);
  }
  for(const [path,updates] of byPart) {
    const tree=edits.readPart(path);
    let dirty=false;
    for(const ns of [OOXML_NAMESPACE.wordprocessingml,OOXML_NAMESPACE.strictWordprocessingml]){
      for(const pr of findOoxmlElements(tree,ns,'sdtPr') as Xml[]){
        const node=wordControlBinding(pr as OoxmlXmlElement);
        if(!node)continue;
        const store=getOoxmlAttribute(node,ns,'storeItemID');
        const mark=node.attributes.find((a:{name:Name})=>a.name.namespaceUri===bindingChecksumNamespace && a.name.localName==='storeItemChecksum');
        if(!store || !mark)continue;
        const key=store.toUpperCase()+':'+mark.value;
        if(!updates.has(key))continue;
        // A stale or ambiguous checksum has no known encoding. Remove
        // only that optional attribute if the underlying bytes changed.
        setOoxmlAttribute(node,mark.name,updates.get(key));
        dirty=true;
      }
    }
    if(dirty)edits.write(path,tree);
  }
}
