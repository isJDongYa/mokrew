// Exercise real transforms without warming the old coordinate conversions
// through the separate dispatch microbenchmark. Vary each preview, then
// publish, undo, redo and check the edited file in a fresh native session.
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
  const all=items=>items.flatMap(s=>[s,...(s.children?all(s.children):[])]);
  const files={};
  for(const sample of ['P047','P130','P131']){
    const name=sample+'.pptx',bytes=readFileSync(join(inputs,name));
    const result=files[sample]={input:sha(bytes),preflight:[],commit:[]};
    const session=open(name,bytes),receipts=[];
    const page=doc=>doc.ast().presentation.slides[2];
    const target=doc=>all(page(doc).elements).find(s=>sample==='P047'?s.id==='8':sample==='P130'?s.id==='71':s.name==='Dispatch station group');
    const source=target(session);
    const shapeId=source.id;
    try{
      for(let i=0;i<64;i++){
        const ast=session.ast(),state=session.state();
        const bounds={...source.bounds,x:source.bounds.x+(i+1)*1270};
        const command={kind:'presentation.setShapeTransform',slideId:page(session).id,shapeId,bounds};
        const opts={baseRevision:state.revision};
        const t0=performance.now();
        const trial=session.preflight(command,opts);
        result.preflight.push(performance.now()-t0);
        assert(trial.changed);assert.strictEqual(session.ast(),ast);assert.deepEqual(session.state(),state);
        const start=performance.now();
        const actual=session.apply(command,opts);
        result.commit.push(performance.now()-start);
        assert.equal(actual.revision,state.revision+1);
        assert.deepEqual(trial.changedNodeIds,actual.changedNodeIds);
        assert.deepEqual(trial.changedParts,actual.changedParts);
        assert.deepEqual(target(session).bounds,bounds);
        receipts.push(trial);
      }
      result.receipts=sha(JSON.stringify(receipts));
      const final=session.ast();
      assert(session.undo());assert(session.redo());assert.strictEqual(session.ast(),final);
      const reopened=open(name,session.save());
      try{
        assert.deepEqual(target(reopened).bounds,target(session).bounds);
        result.objects=sha(JSON.stringify(all(page(reopened).elements).map(
          ({id,bounds,startConnection,endConnection})=>({id,bounds,startConnection,endConnection}))));
      }finally{reopened.close()}
    }finally{session.close()}
  }
  process.stdout.write(JSON.stringify(files));
}else nativeStagePairs(import.meta.url,['input','receipts','objects']);
