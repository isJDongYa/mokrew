// The native portion of A-05, measured apart from documents kept by the
// host. No tool result or durable-write time is inferred from these samples.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [mode,tree,inputs]=process.argv.slice(2);
if(mode==='--worker'){
  const {createPptxDocumentSession:open}=await import(pathToFileURL(resolve(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const name='P046.pptx',input=readFileSync(join(inputs,name)),files={};
  const batch=commands=>({kind:'document.batch',commands});
  const hidden=(slideId,value)=>({kind:'presentation.setSlideHidden',slideId,hidden:value});
  for(const variant of ['single','batch']){
    const doc=open(name,input),receipts=[];
    const result=files[variant]={input:sha(input),commit:[],rollback:[],undo:[]};
    try{
      const ids=doc.ast().presentation.slides.slice(0,4).map(s=>s.id);
      assert.equal(new Set(ids).size,4);
      const operations=ids.map(id=>hidden(id,true));
      const submitted=variant==='single'?operations:[batch(operations)];
      const failed=batch([...operations,hidden('987654321',true)]);
      for(let turn=0;turn<64;turn++){
        const original=doc.ast(),state=doc.state();
        assert(!state.dirty&&!state.canUndo);
        const rejected=performance.now();
        assert.throws(()=>doc.apply(failed,{baseRevision:state.revision}),/not found/u);
        result.rollback.push(performance.now()-rejected);
        assert.strictEqual(doc.ast(),original);assert.deepEqual(doc.state(),state);
        const start=performance.now();
        const outputs=submitted.map((cmd,index)=>doc.apply(cmd,{baseRevision:state.revision+index}));
        result.commit.push(performance.now()-start);
        assert.deepEqual(outputs.flatMap(item=>item.affectedSlideIds),ids);
        assert.equal(doc.state().revision,state.revision+submitted.length);
        assert(doc.ast().presentation.slides.slice(0,4).every(item=>item.hidden));
        receipts.push(outputs.map(({changedNodeIds,changedParts,baseRevision})=>({changedNodeIds,changedParts,baseRevision})));
        const undo=performance.now();
        for(let i=0;i<submitted.length;i++)assert(doc.undo());
        result.undo.push(performance.now()-undo);
        assert(!doc.undo());assert.strictEqual(doc.ast(),original);assert(!doc.state().dirty);
      }
      for(let i=0;i<submitted.length;i++)assert(doc.redo());
      assert(!doc.redo());
      const reopened=open(name,doc.save());
      try{
        assert(reopened.ast().presentation.slides.slice(0,4).every(item=>item.hidden));
        result.reopened=sha(JSON.stringify(reopened.ast().presentation.slides.map(s=>[s.id,s.hidden===true])));
      }finally{reopened.close()}
      result.receipts=sha(JSON.stringify(receipts));
    }finally{doc.close()}
  }
  assert.equal(files.single.reopened,files.batch.reopened);
  process.stdout.write(JSON.stringify(files));
}else nativeStagePairs(import.meta.url,['input','receipts','reopened']);
