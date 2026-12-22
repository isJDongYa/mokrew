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
    if (target!==path || queued) return;
    // In the interval between a successful replacement and its acknowledgement
    // request the next native transaction. Use the actual settled revision.
    const state=owner.get(id);
    atWrite.root=state.revision;
    atWrite.digest=digest();
    atWrite.clean=state.cleanCursor;
    queued=owner.command(id,{command,revision:state.revision},false);
  }}});
  const saving=call('save',{revision:first.revision});
  let saved;
  try {
    const {bytes,receipt}=await Promise.race([save.promise,saving.then(()=>{throw Error('Save did not compile')})]);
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
  } finally {
    release.resolve();
    try {
      saved=await saving;
      assert.ok(queued);
      await queued;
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
  const onDisk=await cold(path);
  assert.equal(onDisk.value,changed);
  const actual=await query(selector=>invoke('document_read',{id,...selector}));
  if(format==='docx') {
    const paragraphs=await invoke('document_read',{id,word:{scope:'search',query:command.text}});
    assert.equal(paragraphs.content.word.items.length,1);
    assert.equal((await invoke('document_read',{path,word:{scope:'search',query:command.text}})).content.word.items.length,0);
  } else assert.equal(actual.value,queuedValue);
  record('acknowledged',{atWrite,command,saved,after,live:actual,disk:onDisk,
    native:current.state?.()});
  assert.throws(()=>provider.saved(id,readFileSync(exportPath)),{code:'DOCUMENT_STALE_SAVE'});
  assert.equal((await status()).dirty,true);
  record('late-export-refused',{code:'DOCUMENT_STALE_SAVE',state:await status()});
  copyFileSync(path,join(out,'first.'+format));
  await shot('publication-later');
  copyFileSync(shadow,path);
  const beforeConflict=digest();
  await assert.rejects(call('save',{revision:after.revision}),failure=>{
    record('external-change',{code:failure.code,reason:failure.message});
    return /外部|磁盘|修改/u.test(failure.message);
  });
  assert.equal(digest(),beforeConflict);
  assert.equal((await status()).dirty,true);
  const copy=await call('save',{revision:after.revision,path:nextPath});
  const final=await cold(nextPath);
  if(format==='docx') {
    assert.equal((await invoke('document_read',{path:nextPath,word:{scope:'search',query:command.text}})).content.word.items.length,1);
    assert.equal(final.value,changed);
  } else assert.equal(final.value,queuedValue);
  assert.equal(copy.dirty,false);
  assert.equal(copy.savedNode,after.historyNode);
  assert.equal(digest(),beforeConflict);
  copyFileSync(nextPath,join(out,'later.'+format));
  record('verified',{first:saved.version,output:sha(readFileSync(nextPath)),copy,final});
}
