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
// Exercise the installed workbook provider and host. A child exits only at a
// confirmed replacement, before the host can observe the receipt.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {copyFileSync,chmodSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,statSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync} from 'fflate';

const [phase,folder]=process.argv.slice(2);
const root=realpathSync('tmp/arch07');
const dir=folder??mkdtempSync(join(root,'workbook-publication-'));
assert.ok(realpathSync(dir)===dir&&dir.startsWith(root+'/workbook-publication-'));
const fixtures=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx');
const project=join(dir,'project');
const source=join(fixtures,'arch07-X417-73b932fb.xlsx');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const digest=file=>hash(readFileSync(file));
const log=(key,value)=>writeFileSync(join(dir,key+'.json'),JSON.stringify(value,null,2)+'\n');
const read=key=>JSON.parse(readFileSync(join(dir,key+'.json')));
const path=join(project,'book.xlsx');
const build=buildId();
if(!phase){
  mkdirSync(project);
  console.log(dir);
  const original=digest(source);
  for(const [stage,expected] of [['queue',0],['grid',0],['lost',47],['recover',0],['repeat',0]]){
    const child=spawnSync(process.execPath,[process.argv[1],stage,dir],{stdio:'inherit',timeout:180000});
    assert.equal(child.status,expected,stage+' '+(child.error?.message??child.signal??child.status));
    assert.equal(digest(source),original);
    console.log('verified',stage);
  }
  assert.deepEqual(read('recover').file,read('repeat').file);
  log('verified',{build,original,output:digest(path)});
} else {
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=project;
  const {RunningTree}=await installed('tree/dist/startup.js');
  const app=new RunningTree(join(dir,phase==='queue'||phase==='grid'?phase:'recovery'));
  const workspace=(await app.dispatch('workspace.add',{path:project})).id;
  const owner=app.tree.startById('mokrew.documents');
  const provider=app.tree.startById('mokrew.document.xlsx');
  const sample=phase==='grid'?join(fixtures,'arch07-row-pages-078d53cfc936.xlsx'):source;
  if (phase!=='recover' && phase!=='repeat') copyFileSync(sample,path);
  if (phase==='grid'){
    // Expand the tiny sparse fixture in this disposable project only. The
    // ordinary reader selects its paged compiler above 20 MiB of sheet XML.
    const parts=unzipSync(readFileSync(path));
    const chunks=['<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'];
    for(let i=1;i<=270000;i++)chunks.push('<row r="'+i+'"><c r="A'+i+'"><v>'+i+'</v></c><c r="B'+i+'"><v>'+(i+1)+'</v></c></row>');
    chunks.push('<row r="1048576"><c r="A1048576"><v>1048576</v></c><c r="B1048576"><v>1048577</v></c></row></sheetData></worksheet>');
    const xml=Buffer.from(chunks.join(''));
    assert.ok(xml.length>20*1024*1024);
    parts['xl/worksheets/sheet1.xml']=xml;
    writeFileSync(path,zipSync(parts,{level:1,mtime:new Date(2021,0,1)}));
    copyFileSync(path,join(dir,'grid-input.xlsx'));
  }
  const open=path=>app.dispatch('document.open',{path,workspace});
  const id=(phase==='recover'||phase==='repeat')?read('lost').id:(await open(path)).id;
  const call=(name,params={})=>app.dispatch('document.'+name,{workspace,id,...params});
  const status=()=>call('status');
  const saved=()=>owner.store.read().documents.find(d=>d.id===id);
  const binding=()=>provider.get(id);
  const active=()=>binding().native;
  const sheet='workbook:sheet:1';
  const update=(value,cell='A1')=>({kind:'sheet.setCell',sheet,cell,value});
  const edit=async command=>call('command',{command,revision:(await status()).revision});
  const file=()=>({sha:digest(path),ino:statSync(path).ino,mtime:statSync(path).mtimeMs});
  const row=async (disk=false,keys=['A1','B1','C1'])=>{
    const cells=[];
    for(const cell of keys){
      const input={...(disk?{path}:{id}),xlsx:{scope:'cell',sheetId:sheet,cell}};
      let r=await app.dispatch('tool.invoke',{name:'document_read',workspace,input});
      if(r.detailResource)r=JSON.parse(app.resources.bytes(r.detailResource));
      assert.equal(r.ok,true,r.text);
      cells.push((r.value??JSON.parse(r.text)).content.xlsx.cell);
    }
    return {cells,values:cells.map(c=>c.value),flags:cells.map(c=>c.calculationIssue?.state??null)};
  };
  const cursor=async()=>({status:await status(),row:await row(),state:active().state()});
  if(phase!=='recover' && phase!=='repeat') await call('mode',{edit:true});
  if(phase==='queue'||phase==='lost'){
    await edit({kind:'workbook.setCalculation',mode:'manual',calculateOnSave:true});
    await edit(update(618));
    assert.deepEqual((await row()).values,[618,418,836]);
  }
  if(phase==='queue'){
    const ready=await cursor();
    const shadow=join(project,'peer.xlsx');
    copyFileSync(source,shadow);
    const other=(await open(shadow)).id;
    const live=binding(),original=live.native;
    const start=Promise.withResolvers(),finish=Promise.withResolvers();
    const before=file();
    const pause=Object.create(original,{serializeForSave:{value:async(...args)=>{
      start.resolve();
      await finish.promise;
      return original.serializeForSave(...args);
    }}});
    live.native=pause;
    const publishing=call('save',{revision:ready.status.revision});
    let queued;
    try {
      await Promise.race([start.promise,publishing.then(()=>assert.fail('Did not wait for calculation'))]);
      // Enter the second user command while the first calculation is suspended.
      queued=owner.command(id,{command:update(725)},false);
      const foreign=await provider.serialize(other,true,{saveId:'foreign'});
      const snapshot=await provider.serialize(id,false);
      writeFileSync(join(dir,'before-calculation.xlsx'),snapshot);
      const errors=[];
      for(const [bytes,receipt] of [[foreign,'foreign'],[snapshot,undefined]]){
        assert.throws(()=>provider.saved(id,bytes,receipt),err=>{
          errors.push({code:err.code,hash:hash(bytes),receipt});
          return err.code==='DOCUMENT_STALE_SAVE';
        });
      }
      assert.deepEqual(file(),before);
      assert.deepEqual(active().state(),ready.state);
      log(phase,{build,id,other,ready,errors,file:before,queued:725});
    }finally{finish.resolve()}
    const accepted=await publishing;
    await queued;
    live.native=original;
    const disk=await row(true),later=await cursor();
    assert.deepEqual(disk.values,[618,619,1238]);
    assert.deepEqual(later.row.values,[725,619,1238]);
    assert.deepEqual(later.row.flags,[null,'cached','cached']);
    assert.ok(later.status.dirty&&later.state.dirty);
    assert.equal(later.status.savedNode,ready.status.historyNode);
    assert.equal(accepted.version,digest(path));
    assert.notEqual(later.status.savedNode,later.status.historyNode);
    copyFileSync(path,join(dir,'first.xlsx'));
    log('committed',{build,id,accepted,disk,later,file:file()});
    await call('save',{revision:later.status.revision});
    assert.deepEqual((await row(true)).values,[725,726,1452]);
    copyFileSync(path,join(dir,'second.xlsx'));
    log('later',{file:file(),after:await cursor()});
  }
  if(phase==='grid'){
    const cell='A1048576';
    await edit(update(4,cell));
    assert.ok(active().ast().paged);
    const before=file(),state=await status(),ctrl=new AbortController();
    const check=AbortSignal.prototype.throwIfAborted;
    let calls=0;
    try{
      AbortSignal.prototype.throwIfAborted=function(){
        if(!ctrl.signal.aborted && new Error().stack.includes('compileGrid') && ++calls===3)ctrl.abort();
        return check.call(this);
      };
      await assert.rejects(owner.save(id,undefined,undefined,state.revision,ctrl.signal),{name:'AbortError'});
    }finally{AbortSignal.prototype.throwIfAborted=check}
    assert.equal(calls,3);
    assert.deepEqual(file(),before);
    assert.deepEqual(await status(),state);
    assert.equal(saved().pending,undefined);
    assert.deepEqual((await row(false,[cell])).values,[4]);
    assert.deepEqual((await row(true,[cell])).values,[1048576]);
    const success=await call('save',{revision:state.revision});
    assert.deepEqual((await row(true,[cell])).values,[4]);
    log(phase,{build,before,state,calls,success,file:file(),cell});
    copyFileSync(path,join(dir,'grid.xlsx'));
  }
  const volatile=()=>row(true,['A1','B1','C1','D1']);
  if (phase==='lost'){
    await edit({...update(null,'D1'),formula:{kind:'normal',text:'RAND()'}});
    const before=await cursor(),files=owner.files;
    let failed;
    owner.files=Object.create(files,{atomicWrite:{value(target,bytes,...args){
      if(target!==path)return files.atomicWrite(target,bytes,...args);
      failed=hash(bytes);
      throw Object.assign(new Error('Failure before staging'),{code:'EIO'});
    }}});
    await assert.rejects(call('save',{revision:before.status.revision}),{code:'EIO'});
    assert.deepEqual(await status(),before.status);
    assert.equal(digest(path),digest(source));
    assert.ok(failed);
    owner.files=Object.create(files,{atomicWrite:{value(target,bytes,...args){
      files.atomicWrite(target,bytes,...args);
      if(target!==path)return;
      const {pending}=saved();
      assert.equal(pending.hash,digest(path));
      assert.equal(pending.hash,failed);
      assert.equal(pending.staging.ino,statSync(path).ino);
      copyFileSync(path,join(dir,'lost.xlsx'));
      log('lost',{build,id,before,failed,file:file(),pending});
      process.exit(47);
    }}});
    await call('save',{revision:before.status.revision});
    assert.fail('save never reached publication');
  }
  if(phase==='recover'||phase==='repeat'){
    const lost=read('lost');
    const state=await status(),cold=await volatile();
    assert.equal(state.dirty,false);
    assert.equal(saved().pending,undefined);
    assert.equal(state.version,lost.pending.hash);
    assert.deepEqual(file(),lost.file);
    assert.deepEqual(cold.values.slice(0,3),[618,619,1238]);
    assert.ok(typeof cold.values[3]==='number'&&cold.values[3]>=0&&cold.values[3]<1);
    const live=await row(false,['A1','B1','C1','D1']);
    assert.deepEqual(live.values,cold.values);
    log(phase,{build,id,state,file:file(),live,cold,native:active().state()});
    if(phase==='repeat'){
      assert.deepEqual(read('recover').cold.values,cold.values);
      await call('mode',{edit:true});
      await edit(update(800));
      const before=await cursor();
      const mode=statSync(project).mode & 0o777;
      chmodSync(project,0o555);
      try{
        await assert.rejects(call('save',{revision:before.status.revision}),/EPERM|EACCES|权限|禁止|写入/u);
        assert.deepEqual(file(),lost.file);
        assert.deepEqual(await status(),before.status);
        assert.deepEqual((await volatile()).values,cold.values);
        log('revoked',{before,file:file(),after:await cursor()});
      }finally{chmodSync(project,mode)}
      const savedAgain=await call('save',{revision:before.status.revision});
      assert.deepEqual((await volatile()).values.slice(0,3),[800,801,1602]);
      log('retry',{savedAgain,file:file(),cold:await volatile(),state:active().state()});
    }
  }
  await app.close();
}
