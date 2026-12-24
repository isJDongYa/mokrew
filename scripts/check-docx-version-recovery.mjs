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
import { buildId, installed } from './document-check.mjs';
// Standalone fault injection. The child owns a fresh runtime, a disposable
// workspace and its own files. No process outside that directory is stopped.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {createHash,randomUUID} from 'node:crypto';
import fs,{copyFileSync,existsSync,mkdirSync,mkdtempSync,readFileSync,readdirSync,realpathSync,rmSync,statSync,writeFileSync} from 'node:fs';
import {syncBuiltinESMExports} from 'node:module';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {after,test} from 'node:test';
import {fileURLToPath} from 'node:url';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createDocxDocumentSession: open,createDocxDocumentSessionWithPassword: unlock,inspectDocxContainer } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtures=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const source=name=>readFileSync(join(fixtures,name));
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const picture='docx-23-valve-marker-pictures.docx';
const images=['docx-72-berth-route.png','docx-87-fallback-certificate.png'];
const form='docx-76-protected-inspection-form.docx';
const protectedFiles=['docx-41-standard-password.docx','docx-41-agile-password.docx'];
const password='Registry-A41-Only';
const nextPassword='replacement '+randomUUID();
const marker=n=>'Revision pair '+n;
const media=n=>source(images[(n-1)%2]);
const pair=(id,n)=>({kind:'document.batch',commands:[
  {kind:'word.setParagraph',paragraphId:id,runs:[{text:marker(n)}]},
  {kind:'word.replaceImage',drawingId:'1',fileName:'pair-'+n+'.png',mimeType:'image/png',base64:media(n).toString('base64')},
]});
const first=s=>s.ast().word.blocks.find(a=>a.type==='paragraph');
function assertPair(s,n) {
  const p=first(s);
  assert.equal(p.text,marker(n));
  assert.equal(s.read({scope:'paragraph',id:p.id}).word.text,marker(n));
  const drawing=s.ast().word.blocks.flatMap(p=>p.runs??[]).find(r=>r.image?.drawingId==='1');
  const image=hash(s.readPreviewResource(drawing.image.resourceId).bytes);
  assert.equal(image,hash(media(n)));
  return {text:marker(n),image};
}
function coldPair(path,n) {
  const bytes=readFileSync(path),s=open(picture,bytes);
  try{return {...assertPair(s,n),sha256:hash(bytes)}} finally{s.close()}
}
const project=root=>join(root,'project');
const file=(root,name=picture)=>join(project(root),name);
const bootstrap=root=>{
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  return new RunningTree(join(root,'data'));
};
async function driver(root,scope) {
  let tree=bootstrap(root);
  if (!scope) {
    const w=await tree.dispatch('workspace.add',{name:'Publication recovery',path:project(root)});
    scope={workspace:w.id,homeWorkspace:w.id};
  }
  const call=(action,args={})=>tree.dispatch('document.'+action,{...scope,...args});
  const owner=()=>tree.tree.startById('mokrew.documents');
  const live=id=>tree.tree.startById('mokrew.document.docx').get(id);
  const restart=async()=>{await tree.close();tree=bootstrap(root)};
  return {scope,call,owner,live,restart,close:()=>tree.close()};
}
function session(env,id){
  const {call,owner,live}=env;
  const act=(op,data)=>call(op,{id,...data});
  const command=command=>act('command',{command});
  const native=()=>live(id).native;
  const status=()=>act('status');
  const raw=()=>owner().store.read().documents.find(d=>d.id===id);
  const edit=n=>command(pair(first(native()).id,n));
  const save=(options={})=>act('save',options);
  const undo=()=>act('command',{direction:'undo'});
  const redo=()=>act('command',{direction:'redo'});
  const versions=async()=>(await act('preview',{view:'word-file-versions'})).content;
  return {act,native,status,raw,edit,save,undo,redo,versions,command};
}
const child=process.argv[4];
const root=child?resolve(process.argv[3]):realpathSync(mkdtempSync(join(tmpdir(),'docx-publish-')));
const pathAt=(root,stage)=>stage.includes('link')||stage.startsWith('racer')?file(root,'new.docx'):file(root);
const sources=Object.fromEntries([picture,form,...images,...protectedFiles].map(name=>[name,hash(source(name))]));
const report={tree:buildId(),sources,observations:[]};
const note=(id,stage,detail)=>report.observations.push({id,stage,...detail});
const prepare=(dir,name=picture)=>{
  mkdirSync(project(dir),{recursive:true});
  copyFileSync(join(fixtures,name),file(dir,name));
};
const withCopy=async(name,run)=>{
  const dir=mkdtempSync(join(root,'copy-'));
  prepare(dir,name);
  const env=await driver(dir);
  try{await run(env,file(dir,name),dir)}finally{await env.close()}
};

if(child) {
  const {call,scope,...rest}=await driver(root);
  const path=file(root),target=pathAt(root,child);
  const {id}=await call('open',{path});
  await call('mode',{id,edit:true});
  const {edit,save,raw,undo}=session({call,...rest},id);
  let formId;
  if(child==='branch'){
    copyFileSync(join(fixtures,form),file(root,form));
    formId=(await call('open',{path:file(root,form)})).id;
    await call('mode',{id:formId,edit:true});
    const field=rest.live(formId).native.ast().word.contentControls[0];
    await call('command',{id:formId,command:{kind:'word.updateContentControl',contentControlId:field.contentControlId,value:'韩力'}});
  }
  const stop=(temporary)=>{
    const {pending,cursor,cleanCursor,revision}=raw();
    if(temporary)assert.equal(pending.hash,hash(readFileSync(temporary)));
    writeFileSync(join(root,'stop.json'),JSON.stringify({id,formId,scope,cursor,cleanCursor,revision,staged:pending?.hash,
      temporary:temporary?.split('/').at(-1)}));
    process.exit(73);
  };
  await edit(1);
  if(child==='draft'||child==='branch'){
    await save();
    await edit(2);
    if(child==='branch'){
      await undo();await undo();await edit(3);
    }
    stop();
  }
  const op=target===path?'renameSync':'linkSync',publish=fs[op];
  fs[op]=(from,to)=>{
    if(to!==target)return publish(from,to);
    if(child.startsWith('racer')){
      // The second writer can have identical bytes, but owns a different inode.
      writeFileSync(target,child==='racer-identical'?readFileSync(from):source(picture),{flag:'wx'});
    }
    if(child.startsWith('after-')){
      const pending=raw().pending;
      assert.equal(pending.hash,hash(readFileSync(from)));
      publish(from,to);
      assert.equal(hash(readFileSync(target)),pending.hash);
      stop(op==='linkSync'?from:undefined);
    }
    stop(from);
  };
  syncBuiltinESMExports();
  await save({path:target});
  throw new Error('The isolated publication point was not reached');
}else{
  after(()=>{
    try{
      for(const [name,digest] of Object.entries(sources))assert.equal(hash(source(name)),digest);
      if(process.argv[3]){
        const dest=resolve(process.argv[3]);
        mkdirSync(dest,{recursive:true});
        writeFileSync(join(dest,'version-recovery.json'),JSON.stringify(report,null,2)+'\n');
      }
    }finally{rmSync(root,{recursive:true,force:true})}
  });
  for(const stage of ['before-rename','after-rename','before-link','after-link','racer-identical','racer-original','draft','branch']){
    test('SV-11 crash and cold restart '+stage,async()=>{
      const dir=mkdtempSync(join(root,'crash-'));
      prepare(dir);
      const path=file(dir),target=pathAt(dir,stage);
      const stopped=spawnSync(process.execPath,[fileURLToPath(import.meta.url),process.argv[2]??resolve(fixtures,'../..'),dir,stage],{
        env:{...process.env,TMPDIR:dir},timeout:60000,encoding:'utf8'});
      assert.equal(stopped.status,73,stopped.stderr);
      const stop=JSON.parse(readFileSync(join(dir,'stop.json')));
      const {id,scope}=stop;
      const published=stage.startsWith('after-'),prior=stage==='draft'||stage==='branch';
      const racing=stage.startsWith('racer');
      const expected=stage==='draft'?2:stage==='branch'?3:1;
      if(published)assert.equal(coldPair(target,1).sha256,stop.staged);
      if(prior)coldPair(path,1);
      else if(!published||target!==path)assert.equal(hash(readFileSync(path)),sources[picture]);
      if(stage==='before-link')assert.equal(existsSync(target),false);
      const competitor=racing?hash(readFileSync(target)):undefined;
      if(racing)assert.equal(competitor,stage==='racer-identical'?stop.staged:sources[picture]);
      const env=await driver(dir,scope);
      try{
        const {act,edit,status,save,native,raw,undo,redo,versions}=session(env,id);
        const recovered=await status();
        const selected=published?target:path;
        assert.equal(recovered.path,selected);
        assert.equal(recovered.version,hash(readFileSync(selected)));
        assert.equal(recovered.dirty,!published);
        assert.equal(recovered.mode,'edit');
        assert.equal(recovered.cursor,published?0:stop.cursor);
        assert.equal(recovered.cleanCursor,published?0:stop.cleanCursor);
        assert.equal(recovered.canUndo,!published);
        assert.equal(recovered.canRedo,false);
        assert.equal(raw().pending,undefined);
        if(published)assert.equal(raw().docxSelections,undefined);
        assert.equal(readdirSync(project(dir)).some(f=>f.endsWith('.tmp')),false);
        const v=await versions();
        assert.equal(v.loadedVersion,recovered.version);
        assert.equal(v.disk.file.version,recovered.version);
        assert.equal(v.conflict,false);
        assert.equal(v.backup?.version,prior||stage==='after-rename'?sources[picture]:undefined);
        await act('preview');
        const pair=assertPair(native(),expected);
        assert.equal(native().state().dirty,recovered.dirty);
        assert.equal(native().state().cursor,recovered.cursor);
        if(!published){
          for(let i=stop.cursor;i>0;i--)assert.equal((await undo()).cursor,i-1);
          assert.equal((await status()).canUndo,false);
          assert.equal((await status()).dirty,stop.cleanCursor!==0);
          assert.equal(native().state().dirty,stop.cleanCursor!==0,'recovery base is not necessarily the last published revision');
          for(let i=1;i<=stop.cursor;i++)assert.equal((await redo()).cursor,i);
          assertPair(native(),expected);
        }
        if(racing)await assert.rejects(save({path:target}),/已存在/u);
        await edit(4);
        assertPair(native(),4);
        await undo();assertPair(native(),expected);
        await redo();assertPair(native(),4);
        const final=await save();
        assert.equal(final.dirty,false);
        const disk=coldPair(selected,4);
        assert.equal(disk.sha256,final.version);
        if(racing)assert.equal(hash(readFileSync(target)),competitor);
        if(stop.formId){
          const f=session(env,stop.formId);
          await f.act('preview');
          const formState=await f.status();
          assert.equal(formState.dirty,true);
          const [field,,locked]=f.native().ast().word.contentControls;
          assert.equal(field.text,'韩力');
          const fill=(target,value)=>({kind:'word.updateContentControl',contentControlId:target.contentControlId,value});
          await assert.rejects(f.command(fill(locked,'禁止')));
          assert.deepEqual(await f.status(),formState);
          await f.command(fill(field,'沈清'));
          await f.undo();assert.equal(f.native().ast().word.contentControls[0].text,'韩力');
          await f.redo();
          await f.save();
          const cold=open(form,readFileSync(file(dir,form)));
          try{
            assert.equal(cold.ast().word.contentControls[0].text,'沈清');
            assert.throws(()=>cold.apply(fill(locked,'禁止')));
            note('SV-11','protected-form',{name:form,depth:formState.cursor,lockBeforeAndAfter:true,saved:hash(readFileSync(file(dir,form)))});
          }finally{cold.close()}
        }
        let afterRestart;
        // Each publication is opened from disk above. Also reboot the whole
        // workspace for one replace, one new file and a discarded redo branch.
        if(['after-rename','after-link','branch'].includes(stage)){
          await env.restart();
          const clean=await status();
          assert.equal(clean.dirty,false);
          assert.equal(clean.cursor,0);
          assert.equal(clean.canRedo,false);
          await act('preview');
          assertPair(native(),4);
          afterRestart=clean.cursor;
        }
        note('SV-11',stage,{compiled:stop.staged,competitor,source:target===selected?'destination':'original',
          loadedVersion:v.loadedVersion,backup:v.backup?.version,depth:recovered.cursor,clean:recovered.cleanCursor,
          dirty:recovered.dirty,mode:recovered.mode,pair,disk,afterRestart});
      }finally{await env.close()}
    });
  }
}

function assertPrivate(directory,secrets) {
  let count=0;
  for(const path of readdirSync(directory,{recursive:true})){
    const name=join(directory,path);
    if(!existsSync(name)||!statSync(name).isFile())continue;
    const bytes=readFileSync(name);
    for(const str of secrets){
      assert.equal(bytes.includes(Buffer.from(str)),false,'plaintext found in '+path);
      assert.equal(bytes.includes(Buffer.from(str,'utf16le')),false,'plaintext found in '+path);
    }
    count++;
  }
  assert.ok(count>0);
  return count;
}
async function assertEncrypted(path,key,marker,reject){
  const data=readFileSync(path),format=inspectDocxContainer(data);
  assert.equal(format.kind,'encrypted');
  await assert.rejects(unlock(picture,data,{password:reject}),{code:'INVALID_OFFICE_PASSWORD'});
  const decoded=await unlock(picture,data,{password:key});
  try{
    assert.ok(decoded.ast().word.blocks.some(p=>p.text===marker));
    assert.throws(()=>decoded.serialize(),/encrypted source/u);
    return {sha256:hash(data),method:format.method};
  }finally{decoded.close()}
}
if(!child)for(const name of protectedFiles)test('SV-07 private history and protected recovery '+name,
  ()=>withCopy(name,async(env,path,dir)=>{
    const {call,owner}=env;
    const original=hash(readFileSync(path));
    const secret='Private draft '+randomUUID();
    const secrets=[password,nextPassword,secret];
    await assert.rejects(call('open',{path}),{code:'office-password-required'});
    await assert.rejects(call('open',{path,password:'invalid'}),{code:'office-password-required'});
    assert.equal(hash(readFileSync(path)),original);
    const {id}=await call('open',{path,password});
    await call('mode',{id,edit:true});
    const {raw,status,save,command,native,act,undo,redo,versions}=session(env,id);
    await command({kind:'word.insertParagraph',text:secret});
    const before=await status();
    const state=raw();
    assert.ok(state.protectedHistory);
    assert.deepEqual(state.history,[]);
    assert.equal(state.protectedHistory.length,1);
    assert.equal(hash(readFileSync(join(owner().store.paths.documents,state.recoveryBase))),original);
    const checkpoints=[assertPrivate(dir,secrets)];
    const cancel=new AbortController();
    cancel.abort();
    const destination=file(dir,'protected-copy.docx');
    await assert.rejects(owner().saveProtectedOfficeCopy(id,destination,nextPassword,before.revision,cancel.signal),{name:'AbortError'});
    assert.equal(existsSync(destination),false);
    assert.deepEqual(await status(),before);
    await env.restart();
    // The native binding is ephemeral. Persisting its authority would let
    // pre-restart requests act on a newly restored document.
    const restored=await status();
    assert.ok(before.binding);
    assert.notEqual(restored.binding,before.binding);
    const durable=value=>JSON.parse(JSON.stringify({...value,binding:undefined}));
    assert.deepEqual(durable(restored),durable(before));
    await act('preview');
    const rebound=await status();
    assert.ok(rebound.binding);
    assert.notEqual(rebound.binding,before.binding);
    assert.deepEqual(durable(rebound),durable(before));
    const contains=()=>native().ast().word.blocks.some(p=>p.text===secret);
    assert.equal(contains(),true);
    assert.throws(()=>native().serialize(),/encrypted source/u);
    await undo();assert.equal(contains(),false);
    await redo();assert.equal(contains(),true);
    const seen=[],publish=fs.renameSync,link=fs.linkSync;
    const inspect=(op,from,to)=>{
      if(to.startsWith(project(dir)+'/')){
        const bytes=readFileSync(from);
        seen.push(inspectDocxContainer(bytes).kind);
        assert.equal(seen.at(-1),'encrypted');
      }
      return op(from,to);
    };
    const other=file(dir,'saved-as.docx');
    let same,copy,renamed;
    try{
      fs.renameSync=(...args)=>inspect(publish,...args);
      fs.linkSync=(...args)=>inspect(link,...args);
      syncBuiltinESMExports();
      const saved=await save();
      assert.equal(saved.dirty,false);
      assert.equal((await versions()).backup.version,original);
      same=await assertEncrypted(path,password,secret,nextPassword);
      await save({path:destination,password:nextPassword,revision:saved.revision});
      assert.deepEqual(JSON.parse(JSON.stringify(await status())),JSON.parse(JSON.stringify(saved)));
      assert.equal(hash(readFileSync(path)),same.sha256);
      copy=await assertEncrypted(destination,nextPassword,secret,password);
      const result=await save({path:other,revision:saved.revision});
      assert.equal(result.path,other);
      assert.equal(result.dirty,false);
      renamed=await assertEncrypted(other,password,secret,nextPassword);
    }finally{
      fs.renameSync=publish;fs.linkSync=link;syncBuiltinESMExports();
    }
    assert.deepEqual(seen,['encrypted','encrypted','encrypted']);
    checkpoints.push(assertPrivate(dir,secrets));
    const credentials=[raw().password,raw().protectedHistory.credential];
    await act('discard');
    for(const id of credentials)assert.throws(()=>owner().credentials.get(id));
    await env.restart();
    await assert.rejects(call('open',{path:destination,password}),{code:'office-password-required'});
    const fresh=await call('open',{path:destination,password:nextPassword});
    assert.notEqual(fresh.id,id);
    const visible=(await call('preview',{id:fresh.id})).content.word.blocks;
    assert.ok(visible.some(p=>p.text===secret));
    await call('discard',{id:fresh.id});
    assert.equal(readdirSync(project(dir)).length,3);
    checkpoints.push(assertPrivate(dir,secrets));
    note('SV-07',name,{original,method:inspectDocxContainer(source(name)).method,history:state.protectedHistory.length,
      credentialsReleased:true,aborted:true,seen,same,copy,renamed,filesChecked:checkpoints});
  }));

if(!child)test('SV-09 edits, undo, duplicate save and close cross distinct save phases',()=>withCopy(picture,async(env,path)=>{
  const {call,live}=env;
  const {id}=await call('open',{path});
  const start=await call('mode',{id,edit:true});
  const {status,edit,save,undo,redo,native,act,versions}=session(env,id);
  await edit(1);
  const firstState=await status();
  await assert.rejects(save({revision:start.revision}),{code:'docx-revision-conflict'});
  assert.deepEqual(await status(),firstState);
  assert.equal(hash(readFileSync(path)),sources[picture]);
  const duringCompilation=async(action,discard=false)=>{
    const entry=live(id),original=entry.native;
    const hold=Promise.withResolvers(),entered=Promise.withResolvers();
    let pause=true;
    entry.native={...original,async serializeForSave(...args){
      const result=original.serializeForSave(...args);
      if(pause){pause=false;entered.resolve();await hold.promise}
      return result;
    }};
    const delayed=save().then(value=>({value}),error=>({error}));
    try{
      await Promise.race([entered.promise,delayed.then(r=>{throw r.error??Error('Compiler hook not reached')})]);
      await action();
    }finally{hold.resolve();entry.native=original}
    const result=await delayed;
    assert.ok(result.error);
    if(discard){
      // The shared publisher checks the session identity before asking the
      // format for a receipt. Assert both that rejection and native disposal.
      assert.equal(result.error.message,'文档会话已关闭或已重新打开，请重新编译');
      assert.throws(()=>original.ast(),{code:'docx-closed'});
    }else assert.match(result.error.message,/当前文档已变更/u);
  };
  await duringCompilation(()=>edit(2));
  assertPair(native(),2);
  assert.equal(hash(readFileSync(path)),sources[picture]);
  await duringCompilation(undo);
  assertPair(native(),1);
  assert.equal(hash(readFileSync(path)),sources[picture]);
  assert.equal((await status()).dirty,true);
  await duringCompilation(save);
  const published=coldPair(path,1);
  assert.equal((await status()).dirty,false);
  await redo();assertPair(native(),2);
  assert.equal((await status()).dirty,true);
  const release=Promise.withResolvers(),delivered=Promise.withResolvers();
  let queued,queuedAt;
  const publish=fs.renameSync;
  const commit=save;
  fs.renameSync=(from,to)=>{
    if(to!==path)return publish(from,to);
    // Queue input as the verified bytes are being published. A delayed
    // caller must see the receipt for this save, never erase the next edit.
    assert.equal(hash(readFileSync(to)),published.sha256);
    queuedAt=hash(readFileSync(from));
    queued=edit(3);
    return publish(from,to);
  };
  syncBuiltinESMExports();
  let receipt;
  try{
    const pending=commit().then(async state=>{delivered.resolve();await release.promise;return state});
    try{
      await Promise.race([delivered.promise,pending]);
      assert.ok(queued);
      await queued;
      assertPair(native(),3);
      assert.equal((await status()).dirty,true);
      assert.equal(native().state().dirty,true);
    }finally{release.resolve()}
    receipt=await pending;
  }finally{fs.renameSync=publish;syncBuiltinESMExports()}
  const disk=coldPair(path,2),late=await status();
  assert.equal(disk.sha256,queuedAt);
  assert.equal(receipt.version,disk.sha256);
  assert.equal(receipt.dirty,false);
  assert.equal(receipt.cleanCursor,2);
  assert.equal(late.cursor,3);
  assert.equal(late.cleanCursor,2);
  assert.equal(late.dirty,true);
  assert.ok(late.revision>receipt.revision);
  await assert.rejects(save({revision:receipt.revision}),{code:'docx-revision-conflict'});
  assert.deepEqual(await status(),late);
  assert.equal((await versions()).backup.version,published.sha256);
  assert.equal(hash(readFileSync(path)),disk.sha256);
  await undo();assertPair(native(),2);
  assert.equal((await status()).dirty,false);
  await redo();assertPair(native(),3);
  await save({revision:(await status()).revision});
  const last=coldPair(path,3);
  await edit(4);
  await duringCompilation(()=>act('discard'),true);
  assert.equal(hash(readFileSync(path)),last.sha256);
  await assert.rejects(status(),/关闭/u);
  note('SV-09','running-tree',{published,disk,late:{revision:late.revision,cleanCursor:late.cleanCursor,cursor:late.cursor,
    dirty:late.dirty},receipt:{revision:receipt.revision,cleanCursor:receipt.cleanCursor},last,
    staleRejected:true,duringCompilation:['edit','undo','save','discard']});
}));

if(!child)test('SV-09 SV-11 bounded history keeps the correct published revision and picture pair',()=>{
  const s=open(picture,source(picture),{maxUndoEntries:2});
  const id=first(s).id;
  try{
    s.apply(pair(id,1));
    const old=s.serialize();
    const oldReceipt=s.outputReceipt(old);
    s.apply(pair(id,2));
    const current=s.serialize();
    const currentReceipt=s.outputReceipt(current);
    s.apply(pair(id,3));
    assert.throws(()=>s.acceptSaved(current),/Unknown DOCX output/);
    s.acceptSaved(currentReceipt);
    assert.equal(s.state().dirty,true);
    s.acceptSaved(oldReceipt);
    assertPair(s,3);
    assert.equal(s.historyUsage().undo,2);
    s.undo();assertPair(s,2);
    assert.equal(s.state().dirty,false);
    s.undo();assertPair(s,1);
    assert.equal(s.undo(),false);
    s.redo();s.redo();
    s.apply(pair(id,4));assertPair(s,4);
    s.apply(pair(id,5));assertPair(s,5);
    assert.throws(()=>s.acceptSaved(currentReceipt),/Unknown DOCX output/);
    assert.equal(s.state().dirty,true);
    const depth=s.historyUsage().undo;
    assert.equal(depth,2);
    const latest=s.save();
    assert.equal(s.state().dirty,false);
    const versions=[];
    for(const [n,bytes] of [[1,old],[2,current],[5,latest]]){
      const cold=open(picture,bytes);
      try{versions.push({...assertPair(cold,n),sha256:hash(bytes)})}finally{cold.close()}
    }
    note('SV-09 SV-11','trim',{depth,versions});
  }finally{s.close()}
});
