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
import {createHash} from 'node:crypto';
import {basename,join} from 'node:path';
import {writeFileSync,readFileSync,copyFileSync} from 'node:fs';
import {inputs,prepare,command,checkState} from './check-pptx-owner-revisions.mjs';

const keys=Object.keys(inputs);
export const ownerSamples=Object.values(inputs);
const sha=x=>createHash('sha256').update(x).digest('hex');
export function prepareOwnerCopies(project){
  for(const test of ['copy','remove']){
    const name=basename(inputs[test]);
    writeFileSync(join(project,name),prepare(test));
  }
}
export async function ownerDesktop(ctx){
  const {host,tree,workspace,openOffice,reopenSavedOffice,project,activeDocument,until,hit,shot,saveDocument,savedChecklistSamples}=ctx;
  const surface='.document-body .slide-surface[data-document-page]:not([hidden])';
  const build=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  await ctx.resize(1620,970);
  for(const test of keys){
    const name=basename(inputs[test]),path=join(project,name);
    const report={name,build,initial:sha(readFileSync(path)),events:[]};
    const record=(step,props)=>{
      report.events.push({step,...props});
      writeFileSync(join(savedChecklistSamples,test+'.json'),JSON.stringify(report,null,2));
      console.log('Owner',test,step);
    };
    await openOffice(name,surface);
    let id=await activeDocument();
    const session=()=>host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
    const status=()=>host.runtime.dispatch('document.status',{id});
    const invoke=async(name,input)=>{
      let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{...input,id}});
      if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
      if(!result.ok)throw new Error(result.text);
      return result.value??JSON.parse(result.text);
    };
    if((await status()).mode!=='edit')await hit('edit owner copy','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','switch to edit');
    const base=session().ast(),initial=await status();
    const inspect=async(step,changed)=>{
      const {revision,cursor,dirty}=await status();
      const live=session().ast();
      const read=await invoke('document_read',{pptx:{scope:'slides',detail:true}});
      assert.equal(read.document.revision,revision);
      const ids=read.content.pptx.slides.items.map(s=>s.slideId);
      assert.deepEqual(ids,live.presentation.slides.map(s=>s.id));
      if(!changed)assert.equal(live,base);
      const proof=changed?checkState(test,base,live):undefined;
      assert.equal((await status()).revision,revision);
      record(step,{revision,cursor,dirty,ids,proof});
    };
    await inspect('before',false);
    if(test==='remove'){
      const blocked={kind:'presentation.deleteSlide',slideId:'259'};
      await assert.rejects(invoke('document_edit',{command:blocked,requestId:'blocked-slide',revision:initial.revision}),
        error=>{
          record('blocked',{message:error.message});
          return /Cannot delete PPTX slide 259: .*action 256\/2, 1 blocked/u.test(error.message);
        });
      await inspect('unchanged',false);
      const afterBlock=await status();
      for(const key of ['revision','cursor','dirty'])assert.equal(afterBlock[key],initial[key]);
    }
    const edit=command(test,base);
    await invoke('document_edit',{revision:initial.revision,requestId:'owner-'+test,command:edit});
    await until(async()=>(await status()).cursor===initial.cursor+1,'one transaction');
    await inspect('live',true);
    await shot('owner-'+test+'-live');
    for(const [action,delta,step] of [['撤销',0,'undo'],['重做',1,'redo']]){
      const revision=String((await status()).revision);
      await until(()=>ctx.evaluate(ctx.ui(surface)+'.dataset.documentRevision==='+JSON.stringify(revision)),'render current revision before '+action);
      await ctx.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
      await hit(action,'.office-quick-actions button[aria-label="'+action+'"]:not(:disabled)');
      await until(async()=>(await status()).cursor===initial.cursor+delta,step);
      await inspect(step,!!delta);
    }
    assert.equal(sha(readFileSync(path)),report.initial);
    await saveDocument();
    const previous=id;
    await reopenSavedOffice(name,surface);
    id=await activeDocument();
    assert.notEqual(id,previous);
    assert.equal((await status()).dirty,false);
    await inspect('reopened',true);
    await shot('owner-'+test+'-reopened');
    copyFileSync(path,join(savedChecklistSamples,test+'.pptx'));
    record('verified',{sha:sha(readFileSync(path))});
    if(test!==keys.at(-1))await ctx.toggleMax(false);
  }
}
