// E-07. Interleave two independent readers, race renders with cancellation,
// revision changes and close, and confirm that no stale result is published.
import assert from 'node:assert/strict';
import { randomUUID, createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { setImmediate as nextTurn } from 'node:timers/promises';

const [root,inputs]=process.argv.slice(2);
const load=file=>import(pathToFileURL(join(resolve(root),'node_modules/@mokrew',file)));
const {openPptxDocumentSession:open,createPptxDocumentSession:sync}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {PptxEditorUse}=await load('growth.documents/dist/pptxEditorUse.js');
const signal=()=>new AbortController().signal;
const file='P046.pptx',bytes=readFileSync(join(inputs,file));
const digest=x=>createHash('sha256').update(x).digest('hex');
console.log('build',readFileSync(join(root,'tree-lock.sha256'),'utf8').trim(),'source',digest(bytes));
const page={view:'pptx-agent-page',selector:{page:1,width:640}};
const draw=(d,request=signal(),selector=page.selector)=>d.preview({...page,selector,signal:request,deferred:true});
const abort=error=>error.name==='AbortError';
test('cancellation matches a pending request and its canonical path only',async()=>{
  const leases=new PptxEditorUse(),one=randomUUID(),two=randomUUID();
  const result=[];
  const run=client=>leases.open(file,client,signal(),async signal=>{
    await nextTurn();signal.throwIfAborted();result.push(client);
  });
  const a=run(one),b=run(two);
  assert.equal(leases.cancel('other.pptx',one).cancelled,false);
  assert.equal(leases.cancel(file,randomUUID()).cancelled,false);
  assert.equal(leases.cancel(file,one).cancelled,true);
  assert.equal(leases.cancel(file,one).cancelled,false);
  await assert.rejects(a,abort);await b;
  assert.deepEqual(result,[two]);
  assert.equal(leases.cancel(file,two).cancelled,false);
  leases.attach('d',one);leases.attach('d',two);
  assert.equal(leases.detach('d',one),false);
  assert.equal(leases.detach('d',two),true);
});
test('parallel native readers keep bytes, budgets and cancellation isolated',async()=>{
  const input=Buffer.from(bytes),cancel=new AbortController();
  const first=open(file,input,{signal:signal()});
  const limited=open(file,input,{signal:signal(),readLimits:{maxRelationships:1}});
  const third=open(file,input,{signal:cancel.signal});
  input.fill(0);cancel.abort();
  const [one,two,three]=await Promise.allSettled([first,limited,third]);
  assert.equal(one.status,'fulfilled');assert.equal(two.status,'rejected');
  assert.match(two.reason.message,/maxRelationships|relationship count/u);
  assert.equal(three.status,'rejected');assert.strictEqual(three.reason,cancel.signal.reason);
  assert.equal(digest(one.value.serialize()),digest(bytes));one.value.close();
});
test('two overlapping misses occupy one slot and return independent images',async()=>{
  const d=sync(file,bytes);
  const [a,b]=await Promise.all([draw(d),draw(d)]);
  assert.deepEqual(a,b);assert.notEqual(a.bytes,b.bytes);
  const stats=d.pageCacheStats();
  assert.equal(stats.count,1);assert.equal(stats.misses,2);
  d.clearPageCache();const c=d.preview(page);
  assert.equal(stats.bytes,d.pageCacheStats().bytes);
  assert.deepEqual(c,a);a.bytes.fill(0);assert.deepEqual(b,c);
  d.close();
});
test('aborting one draw leaves a concurrent scan valid and no extra cache allocation',async()=>{
  const d=sync(file,bytes),controller=new AbortController();
  const a=draw(d,controller.signal),b=draw(d,signal(),{page:2,width:640});
  controller.abort();await assert.rejects(a,e=>e===controller.signal.reason);
  const next=await b;assert.equal(next.metadata.page,2);
  assert.deepEqual(d.preview({...page,selector:{page:2,width:640}}),next);
  assert.equal(d.pageCacheStats().count,1);
  d.close();
});
test('cache clear and close both stop in-flight work',async()=>{
  const d=sync(file,bytes);
  for(const action of [()=>d.clearPageCache(),()=>d.close()]){
    const work=draw(d);
    action();await assert.rejects(work,abort);await nextTurn();
    assert.equal(d.pageCacheStats().count,0);assert.equal(d.pageCacheStats().bytes,0);
  }
});
test('an edit cannot relabel an old raster as a new revision',async()=>{
  const d=sync(file,bytes);
  const a=draw(d);
  d.apply({kind:'presentation.setShapeName',slideId:d.ast().presentation.slides[0].id,shapeId:'2',name:'Changed'});
  await assert.rejects(a,/快照版本已变更/u);
  const b=await draw(d);
  assert.equal(b.revision,1);assert.equal(b.revision,d.state().revision);
  assert.deepEqual(b,d.preview(page));d.close();
});
test('cancellable renders and comparisons equal synchronous output byte-for-byte',async()=>{
  for (const name of ['B30.pptx','B100.pptx','B300.pptx',file,'P115.pptx']) {
    const data=readFileSync(join(inputs,name)),d=await open(name,data,{signal:signal()});
    const last=d.ast().presentation.slides.length;
    for (const p of [1,Math.ceil(last/2),last]) {
      const selector={page:p,width:440,compareSaved:true};
      const a=await draw(d,signal(),selector);
      assert.deepEqual(a,d.preview({...page,selector}));
      assert.equal(a.metadata.comparison.changedPixels,0);
      assert.equal(d.pageCacheStats().count,0);
    }
    assert.equal(digest(d.serialize()),digest(data));d.close();
  }
});
