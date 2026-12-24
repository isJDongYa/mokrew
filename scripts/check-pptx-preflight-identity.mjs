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
// Compare candidate receipts to a build that evaluates every dry run.
// The direct tests use fresh native sessions; host timings are reported
// separately by check-pptx-agent-performance.mjs.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
const [oldTree,newTree,inputs,fixtureRoot,output]=process.argv.slice(2);
const dir='node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime';
const load=(tree,file)=>import(pathToFileURL(resolve(tree,dir,file+'.js')));
const [a,b]=await Promise.all([oldTree,newTree].map(tree=>load(tree,'session')));
const {pptxPreflightKey:key}=await load(newTree,'editor/preflightIdentity');
const report={builds:[oldTree,newTree].map(tree=>readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim()),
  inputs:{},guards:[],commands:[],checked:0};
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
function input(name,source){
  const data=readFileSync(source);report.inputs[name]=digest(data);return data;
}
const bytes=input('P047',join(inputs,'P047.pptx'));
const open=(api,source=bytes)=>api.createPptxDocumentSession('input.pptx',source);
const oracle=open(a),live=open(b),other=open(b);
const hidden={kind:'presentation.setSlideHidden',slideId:'256',hidden:true};
const group=live.ast().presentation.slides[2].elements.find(s=>s.id==='8');
const transform={kind:'presentation.setShapeTransform',slideId:'258',shapeId:'8',bounds:{...group.bounds,x:12700}};
const alternate={...transform,bounds:{...transform.bounds,x:25400}};
const equivalent=cmd=>structuredClone(cmd);
const readonly=target=>{
  if(!target||typeof target!=='object')return;
  assert(Object.isFrozen(target));
  for(const value of Object.values(target))readonly(value);
};
const run=(label,cmd,hit=true)=>{
  const ast=live.ast(),state=live.state();
  const start=performance.now();
  const receipt=live.preflight(cmd);
  const first=performance.now()-start;
  const same=equivalent(cmd);
  const clock=performance.now();
  const again=live.preflight(same);
  const repeat=performance.now()-clock;
  assert.deepEqual(receipt,oracle.preflight(cmd));assert.deepEqual(again,receipt);
  readonly(receipt);assert.equal(receipt===again,hit,label);
  assert.strictEqual(ast,live.ast());assert.deepEqual(live.state(),state);
  report.commands.push({label,first,repeat,hit,revision:state.revision});
  return receipt;
};
try{
  assert(key(transform));assert(key(hidden));assert.notEqual(key(transform),key(alternate));
  const initial=run('group',transform);
  assert.throws(()=>{initial.changedParts[0]='wrong'},TypeError);
  assert.throws(()=>{initial.affectedSlideIds.push('999')},TypeError);
  const alien=other.preflight(transform);assert.notStrictEqual(initial,alien);assert.deepEqual(initial,alien);
  const controller=new AbortController();controller.abort();
  assert.throws(()=>live.preflight(transform,{signal:controller.signal}),{name:'AbortError'});
  assert.throws(()=>live.preflight(transform,{baseRevision:55}),/stale/);
  for(let n=0;n<2;n++)assert.throws(()=>live.preflight({...transform,shapeId:'999999'}));
  report.guards.push('frozen','cross-session','abort','old-revision','invalid-id');
  assert.strictEqual(initial,live.preflight(transform));
  const fresh=run('different-argument',alternate);
  assert.notStrictEqual(initial,fresh);
  const next=run('evicted',transform);assert.notStrictEqual(initial,next);
  const altered=equivalent(transform);const former=live.preflight(altered);altered.bounds.x++;
  assert.notStrictEqual(live.preflight(altered),former);
  report.guards.push('parameter','one-entry','caller-mutated');
  for(const bad of [
    {...transform,bounds:{...transform.bounds,x:-0}},
    {...transform,bounds:{...transform.bounds,y:Infinity}},
    {...transform,bounds:{...transform.bounds,x:12.7}},
    {...transform,bounds:{...transform.bounds,custom:1}},
    {...transform,rotation:0},{...hidden,hidden:1},{...hidden,slideId:'2/1'},
    Object.create(hidden),new Proxy(transform,{}),
    Object.defineProperty({...hidden},'hidden',{get:()=>assert.fail('getter must not run')}),
    Object.defineProperty({...hidden},'extra',{value:1}),{...transform,[Symbol()]:true},
  ]){assert.equal(key(bad),undefined);report.checked++}
  run('batch',{kind:'document.batch',commands:[hidden]},false);
  run('extended',{...transform,rotation:30},false);
  const first=run('visibility',hidden);
  const quality=live.preflight(hidden,{checkQuality:true});
  assert(quality.quality);assert.notStrictEqual(quality,first);
  assert.notStrictEqual(quality,live.preflight(hidden,{checkQuality:true}));
  const snapshot=live.ast();
  assert.throws(()=>live.apply(hidden,{signal:controller.signal}),{name:'AbortError'});
  assert.throws(()=>live.apply(hidden,{baseRevision:55}),/stale/);
  assert.throws(()=>live.apply({...hidden,slideId:'999999'}));
  assert.strictEqual(live.ast(),snapshot);assert.equal(live.state().revision,0);
  const commit=live.apply(equivalent(hidden));oracle.apply(hidden);
  assert(commit.changed);assert.equal(live.ast().presentation.slides[0].hidden,true);
  assert.strictEqual(commit.affectedSlideIds,first.affectedSlideIds);
  assert.strictEqual(commit.changedParts,first.changedParts);
  assert.equal(commit.revision,1);assert.equal(commit.transactionId,live.state().id+'/1');
  report.guards.push('abort-before-commit','stale-before-commit','wrong-target','reuse-hidden-plan');
  assert.throws(()=>live.preflight(hidden,{baseRevision:0}),/stale/);
  const noChange=run('after-commit',hidden);assert(!noChange.changed);
  assert.notStrictEqual(noChange,first);
  assert(live.undo()&&oracle.undo());
  const afterUndo=run('after-undo',hidden);assert.notStrictEqual(first,afterUndo);
  assert(live.redo()&&oracle.redo());
  assert.notStrictEqual(run('after-redo',hidden),noChange);
  const saved=live.save();oracle.save();
  assert(!live.state().dirty);
  run('after-save',transform);
  const reopened=open(b,saved);
  try{assert.notStrictEqual(reopened.preflight(transform),live.preflight(transform))}finally{reopened.close()}
  report.guards.push('quality','real-write','undo-redo','new-session-from-save');
  const copy={kind:'presentation.duplicateShape',slideId:'256',shapeId:'2'};
  for(const session of [live,oracle]){
    session.apply(copy);assert(session.undo());
  }
  run('retired-branch',hidden,false);
}finally{oracle.close();live.close();other.close()}
assert.throws(()=>live.preflight(hidden),/closed/);
report.guards.push('closed');
// Publication may reuse the exact same frozen visibility result. Never
// promote plans across a change in inputs, save point or history, or on
// entry points with additional semantics such as replay or idempotency.
for(const mode of ['explicit','changed-argument','quality-only','request','replay','save','intervening','undo','shape']){
  const session=open(b);
  try{
    const cmd=equivalent(mode==='shape'?transform:hidden);
    const trial=session.preflight(cmd,{checkQuality:mode==='quality-only'});
    const prior=session.state();assert.equal(prior.revision,0);assert(!prior.canUndo);
    if(mode==='changed-argument')cmd.hidden=false;
    if(mode==='save'){
      assert.throws(()=>session.acceptSaved(),/saved revision is stale/);
      const bytes=session.serialize();
      const publication=session.outputReceipt(bytes);
      session.acceptSaved(publication);
      assert.throws(()=>session.acceptSaved(publication),/saved revision is stale/);
      const saved=open(b,bytes);
      try{assert.deepEqual(saved.ast().presentation.slides.map(s=>s.id),session.ast().presentation.slides.map(s=>s.id))}
      finally{saved.close()}
    }
    if(mode==='intervening'||mode==='undo'){
      session.apply(transform);
      if(mode==='undo')assert(session.undo());
    }
    const revision=session.state().revision;
    const opts={baseRevision:revision,...(mode==='request'?{requestId:'visibility'}:{})};
    const receipt=mode==='replay'?session.replay(cmd):session.apply(cmd,opts);
    assert.equal(receipt.affectedSlideIds===trial.affectedSlideIds,mode==='explicit',mode);
    if(mode==='request')assert.strictEqual(session.apply(cmd,opts),receipt);
    assert.equal(receipt.changed,mode!=='changed-argument');
    assert.equal(session.state().revision,revision+Number(receipt.changed));
    if(mode!=='shape')assert.equal(session.ast().presentation.slides[0].hidden,cmd.hidden);
    if(receipt.changed){
      const published=session.ast();
      assert(session.undo());assert(session.redo());assert.strictEqual(session.ast(),published);
      const stored=open(b,session.save());
      try{
        assert.equal(stored.ast().presentation.slides[0].hidden,published.presentation.slides[0].hidden);
        assert.deepEqual(stored.ast().presentation.slides[2].elements.find(s=>s.id==='8').bounds,
          published.presentation.slides[2].elements.find(s=>s.id==='8').bounds);
      }finally{stored.close()}
    }else assert(!session.state().canUndo);
    report.guards.push('publish-'+mode);
  }finally{session.close()}
}
const modification='regressions/xsd-vendor-properties/ms-pptx-change-tracking-ids.pptx';
const tracked=open(b,input(modification,join(fixtureRoot,modification)));
try{
  const shape=tracked.ast().presentation.slides[0].elements.find(s=>s.id==='7');
  const move={kind:transform.kind,slideId:'256',shapeId:'7',bounds:{...shape.bounds,x:shape.bounds.x+12700}};
  assert(key(move));assert.notStrictEqual(tracked.preflight(move),tracked.preflight(move));
  assert.notEqual(tracked.apply(move).replayCommand.modificationIds.length,0);
  report.guards.push('new-modification-id');
}finally{tracked.close()}
const path='regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx';
const locked=open(b,input(path,join(fixtureRoot,path)));
try{
  assert.throws(()=>locked.preflight(hidden));
  locked.assertEditable('Mokrew 口令🧪 sample');
  const permit=locked.preflight(hidden);assert.strictEqual(permit,locked.preflight(hidden));
  report.guards.push('locked','authorized');
}finally{locked.close()}
writeFileSync(output,JSON.stringify(report,null,2)+'\n');
console.log(report.commands.length,report.guards.length,report.checked);
