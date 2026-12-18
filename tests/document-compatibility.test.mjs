import assert from 'node:assert/strict';
import { test } from 'node:test';
import { NativeFormat, documentTarget, resolveDecisions } from '../dist/tree/node_modules/@mokrew/document/dist/native.js';
import { reviewDocument, DocumentCopies } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/compatibility.js';
import { compatibilityProtocol as protocol } from '../dist/tree/node_modules/@mokrew/contracts/dist/document-engine.js';

const origin={revision:7,binding:'test',source:'active',version:'base'};
const target={product:'reader',platform:'macos',version:'1',language:'zh',fonts:'local',purpose:'display'};
const flags={local:'allowed',recipient:'supported',checked:['one'],unchecked:[],issues:[],environment:'device-1'};
async function fixture(t,review,policy,checkSave) {
  let value=0;
  const engine=new NativeFormat('docx',{policy,compatibility:{version:'1',review,checkSave},
    open:async()=>({apply:()=>++value,undo:()=>!!(value--),redo:()=>!!(++value),
      acceptSaved:()=>{},serialize:()=>new Uint8Array([value]),close:()=>{},ast:()=>({model:value})})});
  const open=()=>engine.open({id:'a',name:'a.docx',bytes:new Uint8Array([0]),history:[],cursor:0,cleanCursor:0});
  await open();
  t.after(()=>engine.release());
  const request=(review,signal,destination)=>reviewDocument(engine,'a',origin,review,signal,destination);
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
  await assert.rejects(reviewDocument({project:()=>({})},'id',origin,review),{code:'DOCUMENT_REVIEW_UNAVAILABLE'});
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

test('an isolated copy cannot consume an ordinary receipt or survive approval changes',async t=>{
  let valid=true;
  const {request,engine}=await fixture(t,()=>({...flags,copy:{changes:['one'],valid:()=>valid,
    compile:()=>new Uint8Array([42])}}));
  const path='/test/other.docx';
  const prepare=async()=>{
    const r=await request({stage:'copy',targets:[{...target,purpose:'compatible-copy'}]},undefined,path);
    return {planId:r.copy.planId,origin,destination:path,approved:['one']};
  };
  const ordinary=await engine.serialize('a',false,{saveId:'save'});
  const copy=await prepare();
  const run=options=>engine.serialize('a',false,options);
  await assert.rejects(run({saveId:'save',copy}));
  for(const change of [{approved:[]},{approved:['one','one']},{destination:'other'},{origin:{...origin,revision:8}}])
    await assert.rejects(run({copy:{...copy,...change}}));
  assert.deepEqual(await run({copy}),new Uint8Array([42]));
  await assert.rejects(run({copy}));
  engine.saved('a',ordinary,'save');
  const stale=await prepare();
  engine.apply('a',{});
  await assert.rejects(run({copy:stale}));
  const reflow=await prepare();
  valid=false;
  await assert.rejects(run({copy:reflow}));
  const plans=new DocumentCopies();
  const binding={};
  plans.register(binding,path,{copy,origin});
  const args={...copy,revision:7};
  assert.throws(()=>plans.take({},path,7,'base',args));
  assert.throws(()=>plans.take(binding,path,8,'base',args));
  assert.equal(plans.take(binding,path,7,'base',args).planId,copy.planId);
  assert.throws(()=>plans.take(binding,path,7,'base',args));
});

test('ordinary local safety checks do not require a receiver or mutate an authorized export',async t=>{
  const {engine}=await fixture(t,()=>flags,undefined,()=>{ throw new Error('protected') });
  await assert.rejects(engine.serialize('a',false,{saveId:'ordinary'}),/protected/);
  assert.deepEqual(await engine.serialize('a',false),new Uint8Array([0]));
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
    acceptSaved:()=>accepted.push(true), close(){},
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
