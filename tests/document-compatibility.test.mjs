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
import { test } from 'node:test';
import { NativeFormat, resolveDecisions } from '../dist/tree/node_modules/@mokrew/document/dist/native.js';
import { documentTarget, reviewRequest } from '../dist/tree/node_modules/@mokrew/contracts/dist/document-review.js';
import { start as startReviews } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/compatibility/index.js';
import { reviewDocument } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/read-projection.js';
import { compatibilityProtocol as protocol } from '../dist/tree/node_modules/@mokrew/contracts/dist/document-engine.js';

const origin={revision:7,binding:'test',source:'active',version:'base'};
const target={product:'reader',platform:'macos',version:'1',language:'zh',fonts:'local',purpose:'display'};
const flags={local:'allowed',recipient:'supported',checked:['one'],unchecked:[],issues:[],environment:'device-1'};
async function fixture(t,review,policy,checkSave,targets) {
  let value=0;
  const engine=new NativeFormat('docx',{policy,compatibility:{version:'1',review,checkSave,targets},
    open:async()=>({apply:()=>++value,undo:()=>!!(value--),redo:()=>!!(++value),
      restoreCleanCursor(){},outputReceipt:()=>value,acceptSaved:()=>{},serialize:()=>new Uint8Array([value]),close:()=>{},ast:()=>({model:value})})});
  const open=()=>engine.open({id:'a',name:'a.docx',bytes:new Uint8Array([0]),history:[],cursor:0,cleanCursor:0});
  await open();
  t.after(()=>engine.release());
  const reviews=startReviews();
  const request=(review,signal)=>reviewDocument(engine,'a',origin,review,reviews,signal);
  return {engine,request,open};
}

test('review stages stay isolated and incomplete coverage cannot claim recipient support',async t=>{
  const {request,engine}=await fixture(t,async(native,{stage,target,object,viewId,origin:source})=>{
    assert.equal(viewId,'editor');
    assert.deepEqual(source,origin);
    assert.equal(native.ast().model,0);
    assert.equal(stage,'save');
    return {...flags,unchecked:target.version==='2'?['other-part']:[],object,privateSource:'private'};
  },()=>[{rule:'mode',basis:'document',behavior:'manual'}]);
  const review={stage:'save',targets:[target,{...target,version:'2'}],object:'one',viewId:'editor'};
  const r=await request(review);
  assert.equal(r.protocol,protocol);
  assert.deepEqual(r.results.map(item=>item.recipient),['supported','unknown']);
  assert.notEqual(r.results[0].key,r.results[1].key);
  assert.equal(JSON.stringify(r).includes('privateSource'),false);
  assert.deepEqual(r,await request(review));
  for (const bad of [{stage:'print',targets:[target]},{...review,targets:[target,target]},
      {...review,scope:'hidden'},{stage:'copy'},{stage:'save',targets:null}]) await assert.rejects(request(bad));
  assert.deepEqual(await engine.serialize('a',false),new Uint8Array([0]));
  await assert.rejects(reviewDocument({project:()=>({})},'id',origin,review,startReviews()),{code:'DOCUMENT_REVIEW_UNAVAILABLE'});
});

test('conflicting exceptions are reported, explicit settings prevail and observed decisions require evidence',()=>{
  assert.throws(()=>documentTarget({...target,language:''}),TypeError);
  assert.throws(()=>documentTarget(undefined),TypeError);
  const a={rule:'fit',basis:'observed',evidence:'sample-a',behavior:'continuous'};
  const b={...a,evidence:'sample-b',behavior:'steps'};
  assert.throws(()=>resolveDecisions([{...a,evidence:''}]),/依据/);
  assert.deepEqual(resolveDecisions([a,b]),{decisions:[],conflicts:['fit']});
  const base={rule:'fit',basis:'standard',behavior:'reflow'};
  for (const list of [[base,a,b],[a,base,b],[a,b,base]]) {
    assert.deepEqual(resolveDecisions(list),{decisions:[base],conflicts:['fit']});
  }
  assert.deepEqual(resolveDecisions([a,base]),{decisions:[a],conflicts:[]});
  const d={rule:'fit',basis:'document',behavior:'off'};
  for (const list of [[a,b,d],[d,a,b],[b,d,a]]) assert.deepEqual(resolveDecisions(list),{decisions:[d],conflicts:[]});
});

test('late review cannot cross edit, undo, close or cancellation',async t=>{
  let gate;
  const {request,engine,open}=await fixture(t,async()=>{await gate.promise;return flags});
  for (const act of [()=>engine.apply('a',{}),()=>engine.undo('a'),()=>{engine.close('a');return open()}]) {
    gate=Promise.withResolvers();
    const p=request({stage:'inspect'});
    await act();
    gate.resolve();
    await assert.rejects(p,{code:'DOCUMENT_STALE_REVIEW'});
  }
  gate=Promise.withResolvers();
  const a=new AbortController();
  const p=request({stage:'inspect'},a.signal);
  const ok=request({stage:'inspect'});
  a.abort();
  gate.resolve();
  await assert.rejects(p,{name:'AbortError'});
  assert.equal((await ok).results[0].local,'allowed');
});

test('save diagnostics inspect all declared receivers without changing compiled bytes or receipts',async t=>{
  const receivers=[target,{...target,product:'other'}];
  const seen=[];
  const {request,engine}=await fixture(t,(_native,context)=>{
    seen.push([context.target?.product,context.origin.revision]);
    return flags;
  },undefined,undefined,receivers);
  const ordinary=await engine.serialize('a',false,{saveId:'save'});
  const report=await request({stage:'save'});
  assert.deepEqual(report.results.map(r=>r.target),receivers);
  assert.deepEqual(seen,[['reader',7],['other',7]]);
  assert.equal('copy' in report,false);
  const single=await request({stage:'save',targets:receivers.slice(1)});
  assert.deepEqual(single.results,[report.results[1]]);
  const inspect=await request({stage:'inspect'});
  assert.equal(inspect.results.length,1);
  assert.equal(inspect.results[0].target,undefined);
  await assert.rejects(engine.serialize('a',false,{copy:{}}),TypeError);
  engine.saved('a',ordinary,'save');
  assert.deepEqual(await engine.serialize('a',false),ordinary);
});

test('read-only reviews reject output stages, mismatched reports and fabricated write requests',async t=>{
  const {request}=await fixture(t,()=>flags);
  const review={stage:'save',targets:[target]};
  const report=await request(review);
  const service=startReviews();
  assert.deepEqual(Object.keys(service),['inspect']);
  assert.throws(()=>documentTarget({...target,purpose:'compatible-copy'}),TypeError);
  assert.throws(()=>reviewRequest({stage:'copy',targets:[target]}),TypeError);
  for(const changed of [{...report,copy:{}},{...report,origin:{...origin,version:'other'}},
    {...report,stage:'inspect'},{...report,protocol:'unknown'},{...report,results:[]},
    {...report,results:[{...report.results[0],issues:[{code:'x',effect:'loss'}]}]},
    {...report,results:[{...report.results[0],decisions:[{rule:'fit',behavior:'scale',basis:'invented'}]}]},
    {...report,results:[{...report.results[0],target:{...target,product:'different'}}]}]){
    assert.throws(()=>service.inspect(origin,review,changed),{code:'DOCUMENT_REVIEW_UNAVAILABLE'});
  }
  await assert.rejects(reviewDocument({project:()=>assert.fail('invalid stage reached engine')},'a',origin,
    {stage:'copy'},service,undefined,{access:{id:'reader',scopes:['body']}}),TypeError);
});

test('ordinary local safety checks do not require a receiver or mutate an authorized export',async t=>{
  const {engine}=await fixture(t,()=>flags,undefined,()=>{ throw new Error('protected') });
  await assert.rejects(engine.serialize('a',false,{saveId:'ordinary'}),/protected/);
  assert.deepEqual(await engine.serialize('a',false),new Uint8Array([0]));
});

test('only an exact source copy to a new file is identified as original-copy by the save policy', async t => {
  const checked = [];
  const engine = new NativeFormat('pptx', {
    originalIfUnchanged: true,
    compatibility: { version:'1', review:()=>flags, checkSave(_,operation) { checked.push(operation) } },
    open: async () => ({
      outputReceipt:()=>true, restoreCleanCursor(){}, acceptSaved(){}, close(){},
      serialize:()=>new Uint8Array([2]), serializeEncrypted:()=>new Uint8Array([3]),
    }),
  });
  t.after(()=>engine.release());
  await engine.open({id:'a',name:'a.pptx',bytes:new Uint8Array([1]),history:[],cursor:0,cleanCursor:0});
  for (const [saveId,unchanged,options,expected,byte] of [
    ['overwrite',true,{},'save',1],
    ['original',true,{newFile:true},'original-copy',1],
    ['modified',false,{newFile:true},'save',2],
    ['encrypted',true,{newFile:true,password:'fixture'},'save',3],
  ]) {
    const bytes=await engine.serialize('a',unchanged,{saveId,...options});
    assert.deepEqual(bytes,new Uint8Array([byte]));
    assert.equal(checked.pop(),expected);
    engine.saved('a',bytes,saveId);
  }
  assert.equal(checked.length,0);
});

test('receipts also identify an unchanged original, including revision zero',async t=>{
  let revision=0;
  const acknowledgements=[];
  const original=new Uint8Array([9]);
  const engine=new NativeFormat('docx',{originalIfUnchanged:true,open:async()=>({
    apply:()=>++revision,undo:()=>false,redo:()=>false,close:()=>{},serialize:()=>new Uint8Array([1]),
    outputReceipt(bytes){assert.equal(bytes[0],revision===0?9:1);return revision},
    restoreCleanCursor(){},acceptSaved(value){acknowledgements.push(value)},
  })});
  t.after(()=>engine.release());
  await engine.open({id:'a',name:'a.docx',bytes:original,history:[],cursor:0,cleanCursor:0});
  const first=await engine.serialize('a',true,{saveId:'first'});
  engine.apply('a',{});
  await engine.serialize('a',false);
  engine.saved('a',first.slice(),'first');
  const second=await engine.serialize('a',false,{saveId:'second'});
  engine.apply('a',{});
  engine.saved('a',second.slice(),'second');
  assert.equal(revision,2);
  assert.deepEqual(acknowledgements,[0,1]);
});

test('only the current save attempt can publish across overlapping compilers and late exports',async t=>{
  const waiting=Promise.withResolvers(),started=Promise.withResolvers();
  let calls=0;
  const accepted=[];
  const engine=new NativeFormat('docx',{open:async()=>({
    async serialize(){
      const call=++calls;
      if (call===2) {started.resolve();await waiting.promise}
      return Uint8Array.of(call);
    },
    outputReceipt:()=>true,acceptSaved:value=>accepted.push(value), close(){},
  })});
  t.after(()=>engine.release());
  await engine.open({id:'a',name:'file.docx',bytes:Uint8Array.of(0),history:[],cursor:0,cleanCursor:-1});
  const original=await engine.serialize('a',false,{saveId:'previous'});
  const late=engine.serialize('a',false,{saveId:'pending'});
  await started.promise;
  const copy=await engine.serialize('a',false);
  const stale={code:'DOCUMENT_STALE_SAVE'};
  assert.throws(()=>engine.saved('a',original,'previous'),stale);
  assert.throws(()=>engine.saved('a',copy),stale);
  const valid=await engine.serialize('a',false,{saveId:'next'});
  waiting.resolve();
  await assert.rejects(late,stale);
  assert.deepEqual(accepted,[]);
  engine.saved('a',valid.slice(),'next');
  assert.throws(()=>engine.saved('a',copy),stale);
  assert.deepEqual(accepted,[true]);
});
