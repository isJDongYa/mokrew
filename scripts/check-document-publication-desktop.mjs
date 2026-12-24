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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

// Called immediately after real keyboard input in session417. Only the timing
// of the registered provider and fsynced publication is controlled here.
export async function checkPublication(ctx, options, session) {
  const {id,scope,workspace,format,owner,provider,invoke,status,path,record,digest,original,prior}=session;
  const {host,project,savedChecklistSamples:out,shot}=ctx;
  const {changed,query}=options;
  const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
  const call=(op,args={})=>host.runtime.dispatch('document.'+op,{...scope,id,workspace,...args});
  const current=provider.get(id).native;
  if (process.env.MOKREW_PUBLICATION_IDLE==='1') {
    await options.show(changed);
    await ctx.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
    record('idle',{value:changed});
    await shot('publication-idle');
  }
  const first=await status();
  const files=owner.files;
  const binding=owner.engines.get(id);
  const originalProvider=binding.provider;
  const resolve=owner.formatEngine;
  const serialize=originalProvider.serialize;
  // The registry retains bound methods. Wrap exactly that binding, leaving
  // calls to the real engine and the session generation intact.
  const observed=Object.create(originalProvider);
  const save=Promise.withResolvers(), release=Promise.withResolvers();
  const shadow=join(project,'other.'+format);
  const exportPath=join(project,'export.'+format);
  const nextPath=join(project,'later.'+format);
  const cold=async file=>query(selector=>invoke('document_read',{path:file,...selector}));
  const queuedValue=format==='xlsx' ? 4173 : 'ALPHA 4173';
  const command=format==='docx' ? {kind:'word.insertParagraph',text:'Additional paragraph'} :
    format==='xlsx' ? {kind:'sheet.setCell',sheet:prior.sheetId,cell:'A1',value:queuedValue} :
      {kind:'presentation.replaceText',slideId:prior.slideId,search:changed,replacement:queuedValue};
  const sameFile=process.env.MOKREW_PUBLICATION_SAME_FILE==='1';
  const edit=revision=>({id,command,revision,requestId:'publication-next'});
  let queued;
  const atWrite={};
  Object.defineProperty(observed,'serialize',{value:async function(...args) {
    const bytes=await serialize.apply(originalProvider,args);
    if(args[0]===id && args[2]?.saveId) {
      save.resolve({receipt:args[2].saveId,bytes});
      await release.promise;
    }
    return bytes;
  }});
  owner.formatEngine=f=>f===format ? observed : resolve(f);
  binding.provider=observed;
  owner.files=Object.create(files,{atomicWrite:{value(target,bytes,mode,guard) {
    files.atomicWrite(target,bytes,mode,guard);
    if (target!==path) return;
    // In the interval between a successful replacement and its acknowledgement
    // request the next native transaction. Use the actual settled revision.
    const state=owner.get(id);
    atWrite.root=state.revision;
    atWrite.digest=digest();
    atWrite.clean=state.cleanCursor;
    if (!sameFile) queued=invoke('document_edit',edit(state.revision));
  }}});
  const saving=call('save',{revision:first.revision});
  let saved,firstReceipt;
  try {
    const {bytes,receipt}=await Promise.race([save.promise,saving.then(()=>{throw Error('Save did not compile')})]);
    firstReceipt=receipt;
    assert.equal(digest(),original);
    copyFileSync(path,shadow);
    const other=await host.runtime.dispatch('document.open',{...scope,id:undefined,workspace,path:shadow});
    assert.notEqual(other.id,id);
    const token='foreign-'+other.id;
    const foreign=await serialize.call(originalProvider,other.id,true,{saveId:token});
    const exported=await serialize.call(originalProvider,id,false);
    writeFileSync(exportPath,exported,{flag:'wx'});
    const mismatches=[];
    for(const [key,body,saveId] of [[id,foreign,token],[id,exported,undefined],[other.id,bytes,receipt],[id,foreign,receipt]]) {
      assert.throws(()=>provider.saved(key,body,saveId),error=>{
        mismatches.push({key,digest:sha(body),saveId,code:error.code});
        return error.code==='DOCUMENT_STALE_SAVE';
      });
    }
    const active=await status();
    assert.equal(active.dirty,true);
    assert.equal(active.historyNode,first.historyNode);
    assert.equal(digest(),original);
    record('compiling',{first,receipt,compiled:sha(bytes),foreign:sha(foreign),exported:sha(exported),mismatches});
    assert.equal((await cold(exportPath)).value,changed);
    copyFileSync(exportPath,join(out,'export.'+format));
    await shot('publication-wait');
    // Exercise both queue positions. The same-file case requests the edit
    // while the compiled bytes are still waiting to be published.
    if (sameFile) {
      const tail=owner.sessions.tails.get(id);
      let settled=false;
      queued=invoke('document_edit',edit(active.revision)).then(
        value=>({value}),error=>({error})).finally(()=>{settled=true});
      await ctx.until(()=>owner.sessions.tails.get(id)!==tail,'edit admitted behind the save');
      assert.equal(settled,false);
      record('requested-before-write',{revision:active.revision,original});
    }
  } finally {
    release.resolve();
    try {
      saved=await saving;
      assert.ok(queued);
      if (sameFile) {
        // Publication changes the public revision even for an identical
        // AST. Do not retry until the saved node and the target match.
        const {error}=await queued;
        assert.match(error?.message,/版本|过期|修订|重新/u);
        const current=await status();
        assert.equal(current.historyNode,first.historyNode);
        assert.equal(current.dirty,false);
        const target=await query(selector=>invoke('document_read',{id,...selector}));
        assert.equal(target.reply.document.revision,current.revision);
        assert.equal(target.value,changed);
        if (format==='pptx') assert.deepEqual([target.slideId,target.shapeId],[prior.slideId,prior.shapeId]);
        if (format==='xlsx') assert.equal(target.sheetId,prior.sheetId);
        if (format==='docx') assert.equal(target.id,prior.id);
        const request=edit(current.revision);
        const result=await invoke('document_edit',request);
        const once=await status();
        const replay=await invoke('document_edit',request);
        const mismatch=format==='docx'?{...command,text:'Unrelated'}:
          format==='xlsx'?{...command,value:4199}:{...command,replacement:'Unrelated'};
        await assert.rejects(invoke('document_edit',{...request,command:mismatch}),/已用于|标识|请求 ID/u);
        const repeated=await status();
        assert.equal(repeated.historyNode,once.historyNode);
        assert.equal(repeated.revision,once.revision);
        assert.equal(repeated.cursor,first.cursor+1);
        record('verified-retry',{conflict:error.message,current,request,result,replay,once,repeated});
      } else await queued;
    } finally {
      owner.files=files;
      binding.provider=originalProvider;
      owner.formatEngine=resolve;
    }
  }
  const after=await status();
  assert.equal(saved.version,digest());
  assert.equal(saved.version,atWrite.digest);
  assert.equal(saved.savedNode,first.historyNode);
  assert.equal(after.savedNode,first.historyNode);
  assert.notEqual(after.historyNode,after.savedNode);
  assert.equal(after.dirty,true);
  assert.equal(after.cursor,first.cursor+1);
  assert.equal(after.cleanCursor,first.cursor);
  const queuedRead=async (source,present)=>{
    const result=await query(selector=>invoke('document_read',{...source,...selector}));
    if (format==='docx') {
      const paragraphs=await invoke('document_read',{...source,word:{scope:'search',query:command.text}});
      assert.equal(paragraphs.content.word.items.length,Number(present));
    }
    assert.equal(result.value,format==='docx'||!present?changed:queuedValue);
    if (format==='pptx' && options.name==='arch07-P417-8c10f25f.pptx') {
      const {slideId,shapeId}=result;
      const {content}=await invoke('document_read',{...source,pptx:{
        scope:'text',slideId,shapeId,paragraph:0,snapshot:result.reply.content.snapshot,
      }});
      const runs=content.pptx.runs.items.map(({text,color})=>[text,color]);
      record('publication-runs',{live:!!source.id,present,runs});
      assert.deepEqual(runs,[['ALPHA ','#192B3A'],[present?'4173':'4172','#006A7C']]);
    }
    return result;
  };
  const onDisk=await queuedRead({path},false);
  const actual=await queuedRead({id},true);
  record('acknowledged',{atWrite,command,saved,after,live:actual,disk:onDisk,
    native:current.state?.()});
  assert.throws(()=>provider.saved(id,readFileSync(exportPath)),{code:'DOCUMENT_STALE_SAVE'});
  assert.equal((await status()).dirty,true);
  record('late-export-refused',{code:'DOCUMENT_STALE_SAVE',state:await status()});
  copyFileSync(path,join(out,'first.'+format));
  await shot('publication-later');
  // A tool call can settle before the corresponding view update.
  // The user must see the queued edit before it can be chosen for Undo.
  const displayed=async present=>{
    if (format==='docx') {
      const page=ctx.ui(options.surface);
      const text=JSON.stringify(command.text);
      await ctx.until(()=>ctx.evaluate('Boolean('+page+') && [...'+page+
        '.querySelectorAll("p[data-paragraph]")].filter(p=>p.innerText.trim()==='+text+').length==='+Number(present)),
        'queued paragraph '+(present?'visible':'removed'));
    } else {
      await options.show(present?queuedValue:changed);
    }
  };
  await displayed(true);
  const history=async (step,label,expected,dirty,version=saved.version)=>{
    const button='.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)';
    await ctx.until(()=>ctx.evaluate('Boolean('+ctx.ui(button)+')'),step+' action available');
    await ctx.hit(label,button);
    await ctx.until(async()=> (await status()).cursor===expected.cursor,step+' cursor');
    const state=await status();
    assert.equal(state.dirty,dirty);
    assert.equal(state.historyNode,expected.historyNode);
    assert.equal(state.savedNode,first.historyNode);
    assert.equal(digest(),version);
    await queuedRead({id},dirty);
    await displayed(dirty);
    record(step,{revision:state.revision,cursor:state.cursor,historyNode:state.historyNode,savedNode:state.savedNode,dirty});
    await shot('publication-'+step);
    return state;
  };
  await history('undo','撤销',first,false);
  const resumed=await history('redo','重做',after,true);
  if (sameFile) {
    const priorBytes=readFileSync(path);
    await ctx.saveDocument();
    const second=await status();
    assert.equal(second.dirty,false);
    assert.equal(second.savedNode,after.historyNode);
    assert.equal(second.historyNode,second.savedNode);
    assert.equal(second.cursor,resumed.cursor);
    assert.notEqual(second.version,saved.version);
    assert.equal(second.version,digest());
    assert.throws(()=>provider.saved(id,priorBytes,firstReceipt),{code:'DOCUMENT_STALE_SAVE'});
    const retained=await status();
    assert.equal(retained.version,second.version);
    assert.equal(retained.revision,second.revision);
    assert.equal(retained.dirty,false);
    await queuedRead({path},true);
    copyFileSync(path,join(out,'later.'+format));
    record('saved-again',{first:saved.version,second,retained});
    await ctx.reopenSavedOffice(options.name,options.surface);
    const reopened=await ctx.activeDocument();
    assert.notEqual(reopened,id);
    const final=await queuedRead({id:reopened},true);
    await displayed(true);
    await shot('publication-reopened');
    record('verified',{first:saved.version,output:digest(),final});
    return;
  }
  copyFileSync(shadow,path);
  const beforeConflict=digest();
  // A compiled save must lose its receipt if another writer wins on disk.
  // Keep the exact rejected output to simulate a late delivery, not a bad token.
  let abandoned;
  const concurrent=Object.create(originalProvider,{serialize:{value:async (...args)=>{
    const bytes=await serialize.apply(originalProvider,args);
    if(args[0]===id && args[2]?.saveId) abandoned={bytes,receipt:args[2].saveId};
    return bytes;
  }}});
  binding.provider=concurrent;
  owner.formatEngine=f=>f===format ? concurrent : resolve(f);
  try {
    await assert.rejects(call('save',{revision:resumed.revision}),failure=>{
      record('external-change',{code:failure.code,reason:failure.message});
      return /外部|磁盘|修改/u.test(failure.message);
    });
  } finally {
    owner.formatEngine=resolve;
    binding.provider=originalProvider;
  }
  assert.ok(abandoned);
  assert.throws(()=>provider.saved(id,abandoned.bytes,abandoned.receipt),{code:'DOCUMENT_STALE_SAVE'});
  assert.equal(digest(),beforeConflict);
  assert.equal((await status()).dirty,true);
  await queuedRead({id},true);
  assert.equal((await status()).revision,resumed.revision);
  record('conflict-receipt-refused',{digestRejected:sha(abandoned.bytes),revision:resumed.revision});
  // Reaching the old clean cursor must not discard the branch just because
  // its destination was replaced while we were editing.
  const base=await history('conflict-undo','撤销',first,false,beforeConflict);
  const check=await call('status',{checkSource:true});
  assert.equal(check.sourceState,'changed');
  assert.equal(check.canRedo,true);
  assert.equal(check.revision,base.revision);
  const kept=await history('conflict-redo','重做',after,true,beforeConflict);
  const copy=await invoke('document_save',{id,revision:kept.revision,path:nextPath});
  const staleBytes=readFileSync(join(out,'first.'+format));
  assert.throws(()=>provider.saved(id,staleBytes,firstReceipt),{code:'DOCUMENT_STALE_SAVE'});
  assert.equal((await status()).version,copy.version);
  assert.equal((await status()).dirty,false);
  record('prior-receipt-refused',{revision:copy.revision,version:copy.version});
  const final=await queuedRead({path:nextPath},true);
  assert.equal(copy.dirty,false);
  assert.equal(copy.savedNode,after.historyNode);
  assert.equal(digest(),beforeConflict);
  copyFileSync(nextPath,join(out,'later.'+format));
  const title=ctx.ui('.tab[data-document-id="'+id+'"] button.title');
  await ctx.until(()=>ctx.evaluate(title+'?.title==='+JSON.stringify(nextPath)),'saved tab location');
  await shot('publication-copy');
  record('verified',{first:saved.version,output:sha(readFileSync(nextPath)),copy,final});
}
