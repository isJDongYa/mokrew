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
// Exercise the inline byte limit independently of document permissions.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { installed } from '../document-check.mjs';
import { decks } from './support/deck.mjs';

const { output, build: lock } = decks('selection-replies');
const { pptxSelectionReply, takePptxSelectionReply } = await installed('contracts/dist/tool.js');
const { inlineToolResultBytes } = await installed('contracts/dist/schema.js');
const { ToolKit } = await installed('growth.tools/dist/toolkit.js');
const log = {build:lock, threshold:inlineToolResultBytes, cases:[]};
const captured=[];
const toolkit=new ToolKit({}, {}, {create(name,data,scope,mime,source,mode){
  captured.push({data,scope,mime,mode}); return {id:'detail-'+captured.length};
}}, {},()=>{throw Error('not a tool call')});
const ctx={session:{id:'session',workspaceId:'workspace'}};
const compact=(row,tool='document_read')=>toolkit.compactResult(row,ctx,tool);
const sha=input=>createHash('sha256').update(input).digest('hex');
const build=(length=0,extra=0)=>({
  value:{document:{format:'pptx',readSource:'live',revision:4,astRevision:3,id:'real'},
    content:{kind:'pptx.ast-selection',revision:3,snapshot:'live@3',pptx:{
      sample:['界面','𠮷',String.fromCharCode(0xd800),'"}, "views":[]',null,undefined,-0,1.1,Infinity],
      padding:'a'.repeat(length)}}},
  views:[{type:'document',name:'名称\n\t'+'.'.repeat(extra),resource:'real',path:'/test/界面.pptx'}]
});
const encoded=({value,views})=>JSON.stringify({ok:true,text:JSON.stringify(value),value,views});
const size=Buffer.byteLength(encoded(build()));
for(const delta of [-2,-1,0,1,2,22000]){
  const requested=inlineToolResultBytes+delta,deltaBytes=requested-size;
  const {value,views}=build(Math.floor(deltaBytes/2),deltaBytes%2);
  const expected=encoded({value,views});
  assert.equal(Buffer.byteLength(expected),requested);
  const before=captured.length;
  const row=pptxSelectionReply(value,views);
  assert(Object.isFrozen(row));
  const actual=compact(row);
  assert.equal(takePptxSelectionReply(row),false);
  const stored=captured.length>before;
  assert.equal(stored,delta>=0);
  if(stored){
    assert.equal(actual.detailResource,'detail-'+captured.length);
    assert.equal(captured.at(-1).mode,'pptx-ast-detail');
    assert.deepEqual(captured.at(-1).scope,{workspaceId:'workspace',sessionId:'session'});
    assert.equal(captured.at(-1).data.toString(),expected);
  }else{
    assert.equal(JSON.stringify(actual),expected);
    assert.equal(actual.text,JSON.stringify(actual.value));
  }
  log.cases.push({bytes:requested,sha:sha(expected),stored});
}
// Each UTF-16 code unit costs at most 3 bytes encoded directly, 6 when
// escaped as a JSON string. Verify the fixed bytes separately, then
// compare exact serialized results on both sides of the conservative bound.
const fixedBytes=Buffer.byteLength(JSON.stringify({ok:true,text:'',value:null,views:null}))-8;
assert.equal(fixedBytes,39);
const bound=entry=>fixedBytes+9*JSON.stringify(entry.value).length+3*JSON.stringify(entry.views).length;
const checked={tight:0,exact:0,stored:0};
const validate=sample=>{
  const expected=encoded(sample),n=Buffer.byteLength(expected),upper=bound(sample);
  assert(n<=upper);
  const before=captured.length;
  const actual=compact(pptxSelectionReply(sample.value,sample.views));
  if(upper<inlineToolResultBytes)checked.tight++;else checked.exact++;
  assert.equal(captured.length>before,n>=inlineToolResultBytes);
  if(actual.detailResource){
    assert.equal(captured.at(-1).data.toString(),expected);
    assert.equal(captured.at(-1).mode,'pptx-ast-detail');checked.stored++;
  }else assert.equal(JSON.stringify(actual),expected);
};
log.codeUnitCases=[];
for(const delta of [-2,-1,0,1,2]){
  const length=inlineToolResultBytes+delta,pad=length-encoded(build()).length;
  const sample=build(Math.floor(pad/2),pad%2);
  const json=encoded(sample);
  assert.equal(json.length,length);
  validate(sample);
  log.codeUnitCases.push({length,bytes:Buffer.byteLength(json),sha:sha(json)});
}
const near=Math.floor((inlineToolResultBytes-bound(build()))/9);
for(const n of [near-2,near-1,near,near+1,near+2])validate(build(n));
for(const n of [0,1,25,300,2000,4000,8500,16000]){
  for(const char of ['A','图','𠮷','"',String.fromCharCode(92),String.fromCharCode(0),String.fromCharCode(0x1f),
      String.fromCharCode(0xd800),String.fromCharCode(0xdfff),String.fromCharCode(0x2028)]){
    const entry=build();entry.value.content.pptx.padding=char.repeat(n);
    validate(entry);
    const alternate=build();alternate.views[0].path=char.repeat(n);
    validate(alternate);
  }
}
assert(checked.tight>0&&checked.exact>checked.stored&&checked.stored>0);
log.shortReply={fixedBytes,...checked};
const {value,views}=build(5);
const fake={ok:true,text:'{"untrusted":1}',value,views,pptxSelectionReply:true,serialized:'{"other":2}'};
assert.equal(takePptxSelectionReply(fake),false);
assert.equal(compact(fake),fake);
const auth=pptxSelectionReply(value,views);
assert.equal(takePptxSelectionReply({...auth}),false);
assert.equal(takePptxSelectionReply(structuredClone(auth)),false);
assert.equal(takePptxSelectionReply(auth),true);
assert.equal(takePptxSelectionReply(auth),false);
let calls=0;
value.content.pptx.counter={toJSON(){calls++;return 'counter'}};
const single=compact(pptxSelectionReply(value,views));
assert.equal(calls,1);
assert.equal(single.text,JSON.stringify(value));assert.equal(calls,2);
for(const mode of ['saved','docx','document_render']){
  const data=build(12000);
  if(mode==='saved')data.value.document.readSource='saved';
  if(mode==='docx')data.value.document.format='docx';
  const actual=compact(pptxSelectionReply(data.value,data.views),mode==='document_render'?mode:undefined);
  assert(actual.detailResource);
  assert.equal(captured.at(-1).mode,undefined);
  assert.equal(captured.at(-1).data.toString(),encoded(data));
}
log.checks=['untrusted-text','spread','structured-clone','consumed-once','one-serialization','saved','docx','document_render'];
writeFileSync(join(output,'sizes.json'),JSON.stringify(log,null,2)+'\n');
console.log('envelopes',log.cases.length,'additional checks',log.checks.length);
