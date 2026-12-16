// Isolate the native preflight and publish steps of A-04 from host state
// persistence. Every successful edit goes through the ordinary transaction.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [left,right,inputs]=process.argv.slice(2);
if(left==='--worker'){
  const api=await import(pathToFileURL(resolve(right,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const files={};
  for(const sample of ['B30','B100','B300']){
    const bytes=readFileSync(join(inputs,sample+'.pptx'));
    const result=files[sample]={input:sha(bytes),preflight:[],commit:[]};
    const receipts=[];
    const session=api.createPptxDocumentSession(sample+'.pptx',bytes);
    try{
      const original=session.ast();
      const slides=original.presentation.slides;
      assert.equal(slides.length,Number(sample.slice(1)));
      const first=slides[0];
      for(let turn=0;turn<64;turn++){
        const before=session.ast(),revision=session.state().revision;
        const command={kind:'presentation.setSlideHidden',slideId:first.id,hidden:!before.presentation.slides[0].hidden};
        const t0=performance.now();
        const dry=session.preflight(command,{baseRevision:revision});
        result.preflight.push(performance.now()-t0);
        assert.strictEqual(before,session.ast());assert.equal(session.state().revision,revision);
        const start=performance.now();
        const accepted=session.apply(command,{baseRevision:revision});
        result.commit.push(performance.now()-start);
        assert.deepEqual(accepted.changedParts,[first.partPath]);assert.deepEqual(accepted.affectedSlideIds,[first.id]);
        assert.deepEqual(accepted.changedParts,dry.changedParts);assert.equal(accepted.baseRevision,revision);
        assert.equal(session.state().revision,revision+1);
        const updated=session.ast().presentation.slides;
        assert.equal(updated[0].hidden,command.hidden);
        assert(updated.slice(1).every((slide,index)=>slide===slides[index+1]));
        receipts.push(dry);
      }
      result.receipts=sha(JSON.stringify(receipts));
      const final=session.ast();
      assert(session.undo());assert(session.redo());assert.strictEqual(final,session.ast());
    }finally{session.close()}
  }
  process.stdout.write(JSON.stringify(files));
}else nativeStagePairs(import.meta.url,['input', 'receipts']);
