// Check layout results through the same preview entry point used by the
// active session. Compare independent selectors against uncached results.
import assert from 'node:assert/strict';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
const [build,sourceDir,out]=process.argv.slice(2);
const tree=resolve(build),runtime=join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(runtime,'session.js')));
const hash=v=>createHash('sha256').update(v).digest('hex');
const file=readdirSync(sourceDir).find(n=>n.startsWith('pptx-45-')&&n.endsWith('.pptx'));
const input=readFileSync(join(sourceDir,file));
const record={lock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),file,input:hash(input),actions:[]};
function test(limit){
  const doc=open(file,input,{pageCacheBytes:limit});
  const stats=()=>doc.pageCacheStats();
  const read=(args={},extra={})=>doc.preview({view:'pptx-agent-ast',...extra,selector:{scope:'layout',page:1,...args}});
  const label=(action,p)=>record.actions.push({action,limit,...stats(),...(p?{layout:p.pptx.layoutHash,revision:p.revision}:{})});
  try{
    const first=read({shapeId:'4'}),copy=structuredClone(first);
    first.pptx.boxes.items.length=0;
    const second=read({shapeId:'4'});
    assert.deepEqual(second,copy);
    assert(second.pptx.boxes.items.length>0);
    if(limit<4096){assert.equal(stats().count,0);label('bypass-size',second);return}
    assert.equal(stats().layoutHits,1);assert.equal(stats().layoutMisses,1);
    label('independent-replies',second);
    const all=read({limit:100}),state=stats();
    assert(all.pptx.boxes.total>second.pptx.boxes.total);
    assert.equal(state.layoutMisses,2);
    assert.deepEqual(all,read({limit:100,noCache:true}));
    assert.deepEqual(stats(),state);
    label('same-as-uncached',all);
    assert.throws(()=>read({limit:0}));
    assert.throws(()=>read({offset:1}));
    const pages=read({offset:1,limit:2,snapshot:first.snapshot});
    assert.equal(pages.pptx.boxes.offset,1);
    const controller=new AbortController();
    controller.abort();assert.throws(()=>read({limit:100},{signal:controller.signal}),{name:'AbortError'});
    label('validated-pagination-and-abort');
    const saved=read({compareSaved:true,limit:100});
    assert(saved.pptx.baseline);
    const latest=stats();read({compareSaved:true,limit:100});
    assert.deepEqual(stats(),latest);
    label('saved-compare-bypassed');
    doc.apply({kind:'presentation.setTextBoxProperties',slideId:'256',shapeId:'4',properties:{leftInset:48}});
    assert.throws(()=>read({snapshot:first.snapshot}),/快照/);
    const live=read({shapeId:'4'});assert.notEqual(live.snapshot,first.snapshot);
    assert.notEqual(live.pptx.layoutHash,first.pptx.layoutHash);
    assert.equal(stats().layoutMisses,latest.layoutMisses+1);
    label('updated-margins',live);
    assert(doc.undo());const undo=read({shapeId:'4'});
    assert.notEqual(undo.snapshot,first.snapshot);assert.deepEqual(undo.pptx,copy.pptx);
    assert(doc.redo());const redo=read({shapeId:'4'});assert.deepEqual(redo.pptx,live.pptx);
    assert.equal(stats().layoutMisses,latest.layoutMisses+3);
    label('undo-redo',redo);
    for(let i=1;i<=80;i++){
      const cached=read({shapeId:'4',detail:true,characterLimit:i});
      assert.deepEqual(cached,read({shapeId:'4',detail:true,characterLimit:i,noCache:true}));
      assert(stats().bytes<=limit&&stats().count<=128);
    }
    assert(stats().evictions>0);
    label('bounded-and-evicted');
    doc.clearPageCache({fonts:true});assert.equal(stats().bytes,0);
    const after=read({shapeId:'4'});
    assert.deepEqual(after,redo);label('cleared-and-refilled',after);
  }finally{
    doc.close();
    assert.equal(stats().bytes,0);assert.equal(stats().count,0);
    label('closed');
  }
}
for(const limit of [0,256,512*1024])test(limit);
// Separate a native cold/warm comparison from resource registration and
// filesystem I/O. The register/dispatch path is exercised by the tool trials.
const doc=open(file,input);
record.native=[];
try{
  doc.apply({kind:'presentation.setTextBoxProperties',slideId:'256',shapeId:'4',properties:{leftInset:48}});
  const query=noCache=>doc.preview({view:'pptx-agent-ast',selector:{scope:'layout',page:1,shapeId:'4',...(noCache?{noCache:true}:{})}});
  const oracle=query(true);
  for(let n=0;n<12;n++) for(const noCache of n%2?[false,true]:[true,false]){
    doc.clearPageCache();
    const run={n,noCache,stages:[]};
    for(let i=0;i<2;i++){
      const t=performance.now();
      const reply=query(noCache);
      run.stages.push({ms:performance.now()-t,rss:process.memoryUsage.rss()});
      assert.deepEqual(reply,oracle);
    }
    run.stats=doc.pageCacheStats();
    assert.equal(run.stats.count,noCache?0:1);
    record.native.push(run);
  }
}finally{doc.close()}
assert.equal(record.input,hash(readFileSync(join(sourceDir,file))));
writeFileSync(out,JSON.stringify(record,null,2)+'\n');
console.log('layout-cache',record.actions.length,'observations');
