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
import assert from 'node:assert/strict';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

export const main='word/document.xml',store='customXml/item76.xml',file='docx-76-xml-control-mapping.docx';
const ns='http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash';
// Reference table uses a separate byte-at-a-time computation with unsigned
// arithmetic. Derive expectations from the real, uncompressed archive bytes.
const table=Array.from({length:256},(_,index)=>{
  let n=index*2**24;
  for(let i=0;i<8;i++)n=((2*n)^(n>=2**31?175:0))>>>0;
  return n;
});
export function digest(bytes,order='le'){
  let crc=0;
  for(const b of bytes)crc=((crc<<8)^table[(crc>>>24)^b])>>>0;
  const memory=Buffer.alloc(4);new DataView(memory.buffer,memory.byteOffset,4).setUint32(0,crc,order==='le');
  return memory.toString('base64');
}
export function checksummed(xml,parts,order='le',noncanonical=false) {
  if(noncanonical)parts[store]=strToU8("<?xml version='1.0' encoding='UTF-8'?>\n"+strFromU8(parts[store]));
  const hash=order==='stale'?'AQIDBA==':digest(parts[store],order);
  const mark=xml.match(/<w:dataBinding[^>]*\/>/u)[0],bound=mark.replace('/>',' sd:storeItemChecksum="'+hash+'" sd:unknown="preserve"/>');
  const alt=bound.replace('/fac:dispatch[1]/fac:reference[1]','/fac:station[1]');
  return xml.replace('mc:Ignorable="','xmlns:sd="'+ns+'" mc:Ignorable="sd ').replace(mark,bound)
    .replace('<w:id w:val="76101"/>','<w:id w:val="76101"/>'+alt).replace('Choose station','Dockside station C');
}
export const fixture=(bytes,order,noncanonical)=>{
  const parts=unzipSync(bytes);
  parts[main]=strToU8(checksummed(strFromU8(parts[main]),parts,order,noncanonical));
  return zipSync(parts);
};
export function readBinding(w){
  const [a,b]=w.contentControls;
  assert.ok(a.dataBinding.connected&&b.dataBinding.connected);
  const state=[a,b].map(({text,dataBinding})=>{
    const {value,checksumStatus,storeItemChecksum}=dataBinding;
    assert.equal(text,value);
    return {text,checksumStatus,storeItemChecksum};
  });
  assert.equal(state[0].text,'Dockside station C');
  assert.equal(state[0].storeItemChecksum,state[1].storeItemChecksum);
  assert.equal(state[0].checksumStatus,state[1].checksumStatus);
  return {state,align:w.blocks.find(p=>p.id===b.paragraphId).paragraphFormat?.alignment??'left'};
}
export function verifyArchive(bytes,original,order,display=false,full=false){
  const parts=unzipSync(bytes),source=unzipSync(original);
  if(display&&!full)assert.deepEqual(parts[store],source[store]);
  const hash=digest(parts[store],order),xml=strFromU8(parts[main]);
  const stored=[...xml.matchAll(/sd:storeItemChecksum="([^"]+)"/gu)].map(m=>m[1]);
  assert.deepEqual(stored,order==='stale'?[]:[hash,hash]);
  assert.equal(xml.match(/sd:unknown="preserve"/gu).length,2);
  return {hash,stored,data:strFromU8(parts[store])};
}
