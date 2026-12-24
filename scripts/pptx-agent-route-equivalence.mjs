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
// Only compare compiled artifacts here. Live reads and edits use the two
// document routes in check-pptx-agent-history, never these post-save bytes.
import assert from 'node:assert/strict';
import {unzipSync} from 'fflate';

const generated=new Map([
  ['pt',['modelId','cxnId']],['cxn',['srcId','destId','modelId','parTransId','sibTransId']],
  ['prSet',['presAssocID']],['sp',['modelId']],['author',['id']],['cm',['id','authorId']],
  ['reply',['id','authorId']],['track',['id']],['creationId',['id','val']],['fld',['id']],
  ['rowId',['val']],['colId',['val']],
]);
const guid=/^\{[A-F0-9]{8}(?:-[A-F0-9]{4}){3}-[A-F0-9]{12}\}$/iu;
function describe(text){
  const fields=[];
  for(const tag of text.matchAll(/<[\w.-]+:([\w.-]+)\s+[^<>]*>/gu)){
    const allowed=generated.get(tag[1]);
    if(!allowed)continue;
    for(const attribute of tag[0].matchAll(/\s([\w.-]+)="([^"]+)"/gu)){
      const [,key,id]=attribute;
      if(!allowed.includes(key))continue;
      if(key==='val'?!/^\d+$/u.test(id):!guid.test(id))continue;
      fields.push({role:tag[1]+'/'+key,id,start:tag.index+attribute.index+attribute[0].indexOf('"')+1});
    }
  }
  return fields;
}

export function checkPptxRouteEquivalence(original,command,tool){
  if(Buffer.compare(command,tool)===0)return {identical:true};
  const [a,b]=[command,tool].map(bytes=>unzipSync(bytes));
  assert.deepEqual(Object.keys(a).sort(),Object.keys(b).sort());
  const oldIds=new Set(),pairs=new Map(),reverse=new Map(),parts=[];
  for(const [name,bytes] of Object.entries(unzipSync(original))){
    if(name.endsWith('.xml'))for(const {id} of describe(Buffer.from(bytes).toString('utf8')))oldIds.add(id);
  }
  for(const name of Object.keys(a)){
    if(Buffer.compare(a[name],b[name])===0)continue;
    assert.ok(name.endsWith('.xml'),name);
    const [x,y]=[a[name],b[name]].map(bytes=>Buffer.from(bytes).toString('utf8'));
    const fields=describe(x),other=describe(y),roles={};
    assert.equal(fields.length,other.length,name);
    let cursor=0,rebuilt='';
    for(const [i,{id,start,role}] of fields.entries()){
      const next=other[i].id;
      assert.equal(role,other[i].role);
      if(next===id)continue;
      assert.ok(!oldIds.has(id)&&!oldIds.has(next),'Existing identity changed in '+name);
      if(pairs.has(id))assert.equal(pairs.get(id),next,name);
      if(reverse.has(next))assert.equal(reverse.get(next),id,name);
      pairs.set(id,next);reverse.set(next,id);
      roles[role]=(roles[role]??0)+1;
      rebuilt+=x.slice(cursor,start)+next;cursor=start+id.length;
    }
    // Byte-for-byte equality after the proven one-to-one renaming. This also
    // checks non-ID attributes, namespace bindings, ordering and all text.
    assert.ok(Buffer.from(rebuilt+x.slice(cursor)).equals(b[name]),'Unexplained route difference: '+name);
    parts.push({name,roles});
  }
  assert.ok(parts.length&&pairs.size,'Unexpected archive-only route difference');
  return {identical:false,parts,pairs:[...pairs]};
}
