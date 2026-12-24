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
// Compare full page receipts before and after collecting them during planning.
// A single page operation must never supply the page set of another edit.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';

const [before,after,inputs,out]=process.argv.slice(2);
const trees=[before,after];
const sha=b=>createHash('sha256').update(b).digest('hex');
const report={builds:trees.map(t=>readFileSync(join(t,'tree-lock.sha256'),'utf8').trim()),files:{}};
const load=tree=>import(pathToFileURL(resolve(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const builds=await Promise.all(trees.map(load));
const batch=(...commands)=>({kind:'document.batch',commands});
const hide=(slideId,hidden=true)=>({kind:'presentation.setSlideHidden',slideId,hidden});
const nudge=(slideId,shapeIds)=>({kind:'presentation.nudgeShapes',slideId,shapeIds,dx:12700,dy:0});
const sameFields=({changed,changedParts,affectedSlideIds,changedNodeIds,resourceChanges,baseRevision})=>({
  changed,changedParts,affectedSlideIds,changedNodeIds,resourceChanges,baseRevision,
});
const drawing=s=>[s.id,s.bounds,s.children?.map(drawing),s.startConnection,s.endConnection];
const summarize=doc=>sha(JSON.stringify(doc.ast().presentation.slides.map(
  s=>[s.id,s.partPath,s.hidden,s.elements.map(drawing)])));
for(const key of ['P046','P130']){
  const name=key+'.pptx',input=readFileSync(join(inputs,name));
  const run=({createPptxDocumentSession:open})=>{
    const doc=open(name,input),rows=[];
    const apply=(label,command,expected)=>{
      const ast=doc.ast(),state=doc.state();
      const trial=doc.preflight(command);
      assert.strictEqual(doc.ast(),ast);
      assert.deepEqual(doc.state(),state);
      assert(Object.isFrozen(trial.affectedSlideIds));
      const receipt=doc.apply(command);
      assert.deepEqual(sameFields(receipt),sameFields(trial));
      if(expected)assert.deepEqual(receipt.affectedSlideIds,expected,label);
      assert.equal(doc.state().revision,state.revision+Number(receipt.changed));
      if(receipt.changed){
        const edited=doc.ast();assert(doc.undo());assert.strictEqual(doc.ast(),ast);
        assert(doc.redo());assert.strictEqual(doc.ast(),edited);
      }else assert.strictEqual(doc.ast(),ast);
      rows.push({label,...sameFields(receipt),digest:summarize(doc)});
    };
    try{
      apply('first',hide('256'),['256']);
      apply('same-value',hide('256'),[]);
      apply('second',hide('257'),['257']);
      apply('restore-first',hide('256',false),['256']);
      apply('one-command-batch',batch(hide('256')),['256']);
      apply('batch-out-of-order',batch(hide('257',false),hide('256',false),hide('258')),['256','257','258']);
      apply('same-value-batch',batch(hide('256',false),hide('258')),[]);
      const state=doc.state(),ast=doc.ast();
      for(const bad of [batch(hide('256'),hide('0000')),batch(hide('256'),batch(hide('257')))]){
        assert.throws(()=>doc.preflight(bad));assert.throws(()=>doc.apply(bad));
        assert.deepEqual(doc.state(),state);assert.strictEqual(doc.ast(),ast);
      }
      apply('after-rollback',hide('258',false),['258']);
      if(key==='P046'){
        apply('expanded-nudge',nudge('256',['2','3']),['256']);
        apply('nested-batch',batch(hide('257'),nudge('256',['2','3']),hide('258')),['256','257','258']);
        apply('move-page',{kind:'presentation.moveSlide',slideId:'256',position:1});
        apply('post-move-batch',batch(hide('256'),hide('257',false)),['257','256']);
        apply('copy-page',{kind:'presentation.duplicateSlide',slideId:'257'});
        const added=doc.ast().presentation.slides.find(s=>!ast.presentation.slides.some(old=>old.id===s.id));
        assert(added);apply('delete-copy',{kind:'presentation.deleteSlide',slideId:added.id});
        apply('after-retirement',hide('258',false),['258']);
      }else{
        apply('deep-translation',{kind:'presentation.translateShapes',slideId:'258',shapeIds:['71','72'],
          deltaX:12700,deltaY:12700},['258']);
        apply('deep-and-other-page',batch(nudge('258',['71','72']),hide('257')),['257','258']);
      }
      const artifact=doc.save(),reopened=open(name,artifact);
      try{rows.push({label:'reopened',digest:summarize(reopened)})}finally{reopened.close()}
      return rows;
    }finally{doc.close()}
  };
  const [control,actual]=builds.map(run);
  assert.deepEqual(actual,control);
  assert.equal(sha(input),sha(readFileSync(join(inputs,name))));
  report.files[key]={input:sha(input),rows:actual};
}
writeFileSync(out,JSON.stringify(report,null,2)+'\n');
console.log(Object.entries(report.files).map(([key,file])=>[key,file.rows.length]));
