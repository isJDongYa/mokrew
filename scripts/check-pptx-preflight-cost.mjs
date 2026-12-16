// Independent native timing. All receipts are compared across builds and
// each repeated group is a single observation within the worker, not N samples.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL,fileURLToPath} from 'node:url';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
const sha=data=>createHash('sha256').update(data).digest('hex');
const [left,right,source,out]=process.argv.slice(2);
const differentFirst=process.argv.includes('--different-first');
if(left==='--worker'){
  const api=await import(pathToFileURL(resolve(right,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const bytes=readFileSync(source);
  const session=api.createPptxDocumentSession('group.pptx',bytes);
  const initial=session.ast().presentation.slides[2].elements.find(s=>s.id==='8');
  const cmd=x=>({kind:'presentation.setShapeTransform',slideId:'258',shapeId:'8',bounds:{...initial.bounds,x}});
  const frozen=Object.freeze(cmd(12700));
  const result={lock:readFileSync(join(right,'tree-lock.sha256'),'utf8').trim(),input:sha(bytes),phases:[]};
  const check=(tag,commands)=>{
    const times=[],receipts=[],base=session.ast(),state=session.state();
    for(const command of commands){
      const start=performance.now();
      const response=session.preflight(command);
      times.push(performance.now()-start);
      assert.equal(response.baseRevision,state.revision);
      assert(response.changed);
      receipts.push(response);
    }
    assert.deepEqual(state,session.state());assert.strictEqual(base,session.ast());
    result.phases.push({tag,ms:times,total:times.reduce((a,b)=>a+b,0),revision:state.revision,
      digest:sha(JSON.stringify(receipts)),identical:receipts.filter(r=>r===receipts[0]).length});
  };
  try{
    check('cold',[frozen]);
    const repeated=()=>check('same',Array.from({length:80},()=>structuredClone(frozen)));
    const different=()=>check('different',Array.from({length:80},(_,i)=>cmd(12701+i)));
    if(differentFirst){
      different();check('same-after-change',[frozen]);repeated();
    }else{
      repeated();different();check('same-after-change',[frozen]);
    }
    session.apply({kind:'presentation.setSlideHidden',slideId:'256',hidden:true});
    check('after-edit',[frozen]);
    assert(session.undo());check('undo',[frozen]);
    assert(session.redo());check('redo',[frozen]);
    assert.throws(()=>session.preflight(frozen,{baseRevision:0}),/stale/);
    process.stdout.write(JSON.stringify(result));
  }finally{session.close()}
}else{
  const rows=[];
  const run=tree=>{
    const child=spawnSync(process.execPath,[fileURLToPath(import.meta.url),'--worker',tree,source,...(differentFirst?['--different-first']:[])],{encoding:'utf8'});
    assert.equal(child.status,0,child.stderr);
    return JSON.parse(child.stdout);
  };
  for(let i=0;i<6;i++){
    const [baseline,candidate]=i%2?[run(right),run(left)].reverse():[run(left),run(right)];
    assert.equal(baseline.input,candidate.input);
    for(const [index,a]of baseline.phases.entries()){
      const b=candidate.phases[index];
      assert.equal(a.tag,b.tag);
      assert.equal(a.digest,b.digest);
      assert.equal(a.identical,1);
      assert.equal(b.identical,a.tag==='same'?80:1);
    }
    rows.push({round:i+1,baseline,candidate});
  }
  writeFileSync(out,JSON.stringify({node:process.version,differentFirst,rounds:rows})+'\n');
  console.log(rows.length,'pairs');
}
