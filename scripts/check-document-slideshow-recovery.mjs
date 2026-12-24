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
// Run this script from the integration checkout after building. Only a new
// headless Electron child and a throwaway host take part in the crash test.
import assert from 'node:assert/strict';
import {spawnSync,execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {chmodSync,copyFileSync,existsSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,statSync,writeFileSync} from 'node:fs';
import {createServer} from 'node:net';
import {dirname,join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';

const digest=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const file=path=>({hash:digest(path),ino:statSync(path).ino,mtime:statSync(path).mtimeMs});
const save=(dir,label,value)=>writeFileSync(join(dir,label+'.json'),JSON.stringify(value,null,2)+'\n');
const load=(dir,label)=>JSON.parse(readFileSync(join(dir,label+'.json')));
const mode=process.env.MOKREW_RECOVERY_PLAY;
export async function checkShow(ctx,options,session) {
  const {id,workspace,owner,host,scope,prior,path,status}=session;
  const {project,until,hit,shot,evaluate,desktopPid,savedChecklistSamples:dir}=ctx;
  if(mode==='reopen') {
    const lost=load(dir,'lost');
    assert.deepEqual(digest(path),lost.file.hash);
    await options.show(options.changed);
    const state=await status();
    assert.equal(state.dirty,false);
    assert.equal(await evaluate('!!document.querySelector(".office-slideshow[open], [data-slide-inline-editor], .office-review[open]")'),false);
    await shot('recovery-reopened');
    save(dir,'reopened',{state,activeTitle:options.changed,playing:false});
    return;
  }
  assert.equal(mode,'publish');
  const root=dirname(project);
  assert.equal(dirname(root),realpathSync(process.env.MOKREW_TEST_DESKTOP_TEMP_DIR));
  const processLine=execFileSync('/bin/ps',['-p',String(desktopPid),'-o','ppid=,command='],{encoding:'utf8'}).trim();
  assert.equal(Number(processLine.split(/\s+/u)[0]),process.pid);
  assert.ok(processLine.includes('--headless') && processLine.includes('--user-data-dir='+join(root,'profile')));
  await options.show(options.changed);
  const dest=join(project,'playback.pptx');
  const original=digest(path);
  const current=await status();
  const stage='.office-slideshow[open] .office-slideshow-stage';
  await hit('show ribbon','.document-ribbon:not([hidden]) [role=tab][aria-label=放映]');
  await hit('start show','.document-ribbon:not([hidden]) button[aria-label=从当前页放映]');
  const playing=()=>evaluate('document.querySelector("'+stage+'")?.textContent.includes("ALPHA 4172")');
  await until(playing,'title visible in presentation');
  await shot('recovery-playing');
  // The pending journal is read directly here. A status request would
  // settle the publication before the crash boundary.
  const files=owner.files;
  owner.files=Object.create(files,{atomicWriteNew:{value(target,bytes,...args){
    files.atomicWriteNew(target,bytes,...args);
    if(target!==dest)return;
    const state=owner.store.read().documents.find(x=>x.id===id);
    assert.equal(digest(path),original);
    assert.equal(state.pending.hash,digest(dest));
    assert.equal(state.pending.node,current.historyNode);
    assert.equal(state.pending.staging.ino,statSync(dest).ino);
    save(dir,'lost',{id,workspace,current,dest,path,original,root,file:file(dest),pending:state.pending,
      title:options.changed,shape:prior.shapeId,slide:prior.slideId,position:prior.reply.content.pptx.shape.position,
      history:state.history.map(x=>x.kind),playing:true});
    copyFileSync(dest,join(dir,'published.pptx'));
    process.kill(desktopPid,'SIGKILL');
    process.exit(48);
  }}});
  assert.equal(await playing(),true);
  await host.runtime.dispatch('document.save',{...scope,workspace,id,path:dest,revision:current.revision});
  assert.fail('Save As did not reach the publication boundary');
}

async function run() {
  mkdirSync('tmp/arch07',{recursive:true});
  const dir=mkdtempSync(join(realpathSync('tmp/arch07'),'show-recovery-'));
  console.log(dir);
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const build=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  const desktop=async (step,code)=>{
    const port=await new Promise((resolve,reject)=>{
      const socket=createServer().on('error',reject).listen(0,'127.0.0.1',()=>{
        const {port}=socket.address();
        socket.close(()=>resolve(String(port)));
      });
    });
    const child=spawnSync(process.execPath,['scripts/check-desktop.mjs',tree],{
      env:{...process.env,MOKREW_DOCUMENT_TREE:tree,MOKREW_RECOVERY_PLAY:step,MOKREW_PPTX_SCENARIO_ONLY:'1',
        MOKREW_PPTX_SCENARIO:'session417',MOKREW_TEST_RUNTIME_LOCK_PORT:port,MOKREW_CHECKLIST_SAVED:dir,
        MOKREW_TEST_DESKTOP_TEMP_DIR:dir,MOKREW_TEST_SCREENSHOTS:dir},stdio:'inherit',timeout:160000});
    assert.equal(child.status,code,step+' exit '+(child.error??child.signal??child.status));
  };
  await desktop('publish',48);
  const lost=load(dir,'lost');
  const {id,workspace,root,path,dest}=lost;
  const project=dirname(dest);
  assert.equal(dirname(root),dir);
  assert.equal(project,join(root,'Project files'));
  assert.equal(dirname(path),project);
  const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'mokrew');
  const initial=statSync(project).mode & 0o777;
  chmodSync(project,0o555);
  let app;
  try {
    app=new RunningTree(join(root,'state'));
    const call=(key,args={})=>app.dispatch('document.'+key,{workspace,id,...args});
    const state=await call('status');
    assert.equal(state.path,dest);
    assert.equal(state.version,lost.file.hash);
    assert.equal(state.dirty,false);
    assert.deepEqual(file(dest),lost.file);
    const owner=app.tree.startById('mokrew.documents');
    const raw=()=>owner.store.read().documents.find(d=>d.id===id);
    assert.equal(raw().pending,undefined);
    assert.deepEqual(raw().history,[]);
    const read=async selector=>{
      let reply=await app.dispatch('tool.invoke',{name:'document_read',workspace,input:{id,pptx:selector}});
      if(reply.detailResource)reply=JSON.parse(app.resources.bytes(reply.detailResource));
      assert.equal(reply.ok,true,reply.text);
      return (reply.value??JSON.parse(reply.text)).content;
    };
    const page=await read({scope:'slide',page:1});
    const {pptx:{shape}}=await read({scope:'shape',shapeId:lost.shape,slideId:lost.slide,snapshot:page.snapshot,detail:true});
    assert.equal(shape.text,lost.title);
    assert.deepEqual(shape.position,lost.position);
    const after=await call('status');
    assert.notEqual(after.binding,lost.current.binding);
    const rejected=[];
    const refuse=async(key,request,pattern)=>assert.rejects(request,e=>{
      rejected.push({key,code:e.code,reason:e.message});
      return pattern.test(e.message);
    });
    const copy=join(project,'old-review.pptx');
    await refuse('copy',call('save',{revision:after.revision,copy:'compatible-copy',path:copy,
      approved:[],planId:lost.pending.saveId}),/失效|确认|检查|过期/u);
    assert.equal(existsSync(copy),false);
    const editing=await call('mode',{edit:true});
    const command={kind:'presentation.replaceText',slideId:lost.slide,search:lost.title,replacement:'NEXT'};
    await refuse('old-binding',call('command',{command,binding:lost.current.binding,revision:editing.revision}),/绑定|失效|过期/u);
    assert.deepEqual(raw().history,[]);
    const draft=await call('command',{command,revision:editing.revision});
    const changed=await call('status');
    assert.equal(changed.dirty,true);
    await refuse('write',call('save',{revision:changed.revision}),/EPERM|EACCES|权限|写入|禁止/u);
    assert.deepEqual(file(dest),lost.file);
    assert.equal(digest(path),lost.original);
    assert.deepEqual(await call('status'),changed);
    assert.equal(raw().history.length,1);
    save(dir,'verified',{build,state,after,shape,rejected,changed,file:file(dest),original:digest(path),
      cursor:draft.cursor,executed:raw().history.map(h=>h.kind)});
  }finally{
    chmodSync(project,initial);
    if(app)await app.close();
  }
  await desktop('reopen',0);
  console.log('verified',build,lost.file.hash);
}
if (resolve(process.argv[1])===fileURLToPath(import.meta.url)) await run();
