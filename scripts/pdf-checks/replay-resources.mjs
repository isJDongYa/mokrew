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
import {installed} from '../document-check.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtempSync, mkdirSync, copyFileSync, readFileSync, realpathSync, rmSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {verifier, fixtures, out, sample, save, sha} from './support/runtime.mjs';

const { RunningTree } = await installed('tree/dist/startup.js');
const name='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const payloads=['First test input','Second test input'].map(t=>Buffer.from(t));
const start='BEFORE INPUTS',end='AFTER INPUTS';
const options=process.env.MOKREW_PDF_REPLAY_INPUTS;
async function reopen({root,id,workspace,path}){
  const runner=new RunningTree(join(root,'state'));
  try {
    const owner=runner.tree.startById('mokrew.documents');
    const entry=state=>state.documents.find(e=>e.id===id);
    const current=()=>structuredClone(entry(owner.store.read()));
    const mutate=fn=>owner.store.write(state=>{fn(entry(state))});
    const send=(name,data={})=>runner.dispatch(name,{id,workspace,...data});
    const read=async scope=>{
      const response=await runner.dispatch('tool.invoke',{workspace,name:'document_read',input:{id,pdf:{scope}}});
      const result=response.detailResource?JSON.parse(runner.resources.bytes(response.detailResource)):response;
      if(!result.ok)throw new Error(result.text);
      return JSON.parse(result.text).content.items;
    };
    const initial=current();
    assert.equal(initial.cursor,3);
    assert.equal(initial.history.length,3);
    const digests=payloads.map(sha);
    assert.deepEqual(initial.pdfTransactions[1].replay.resources.map(x=>x.sha256),digests);
    const records=[];
    const base=join(owner.folder,initial.recoveryBase);
    const clean=readFileSync(base);
    assert.deepEqual(clean,sample(name));
    for(const dropBoth of [true,false]) {
      mutate(e=>{
        const commands=e.history[1].commands;
        delete commands[0].dataBase64;
        if(dropBoth)delete commands[1].dataBase64;
        else commands[1].dataBase64=Buffer.from('Other test bytes').toString('base64');
      });
      const damaged=current();
      const verify=error=>{
        assert.match(error.message,/第 2 步输入资源不可用.*第 1 项数据.*缺失.*第 2 项数据.*校验停在第 1 步/u);
        assert.match(error.message,dropBoth?/第 2 项数据.*缺失/u:/第 2 项数据.*损坏/u);
        for(const digest of digests)assert.ok(error.message.includes(digest.slice(0,12)));
        assert.doesNotMatch(error.message,/test input|First|Second|\.txt|Base64/);
        records.push({message:error.message,code:error.code});
        return true;
      };
      await assert.rejects(send('document.preview',{page:1}),verify);
      await assert.rejects(read('text'),verify);
      await assert.rejects(send('document.save'),verify);
      assert.deepEqual(current(),damaged);
      assert.deepEqual(readFileSync(path),clean);
      assert.deepEqual(readFileSync(base),clean);
      mutate(e=>Object.assign(e,structuredClone(initial)));
    }
    const check=async (a,b,count)=>{
      const lines=(await read('text')).map(x=>x.text);
      assert.equal(lines.includes(start),a);
      assert.equal(lines.includes(end),b);
      assert.equal((await read('attachments')).length,count);
    };
    await check(true,true,2);
    await send('document.command',{direction:'undo'});
    await check(true,false,2);
    await send('document.command',{direction:'undo'});
    await check(true,false,0);
    await send('document.command',{direction:'redo'});
    await check(true,false,2);
    await send('document.command',{direction:'redo'});
    await check(true,true,2);
    await send('document.save');
    copyFileSync(path,join(out,'restored-inputs.pdf'));
    save('replay-inputs',{pid:process.pid,id,cursor:initial.cursor,source:sha(clean),digests,records,saved:sha(readFileSync(path))});
  } finally {await runner.close()}
}
if(options)await reopen(JSON.parse(options));
else test('PDF-KT-016 missing and substituted inputs abort a replay at the last verified command, retain the draft and permit an exact retry',async()=>{
  const root=realpathSync(mkdtempSync(join(out,'replay-')));
  const project=join(root,'project'),path=join(project,name);
  mkdirSync(project);
  const previous=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  copyFileSync(join(fixtures,name),path);
  const runner=new RunningTree(join(root,'state'));
  try {
    const {id:workspace}=await runner.dispatch('workspace.add',{path:project});
    const {id}=await runner.dispatch('document.open',{workspace,path});
    await runner.dispatch('document.mode',{workspace,id,edit:true});
    const send=async edit=>{
      const {revision}=await runner.dispatch('document.status',{workspace,id});
      return runner.dispatch('document.pdfEdit',{workspace,id,revision,edit});
    };
    const append=(text,y)=>send({operation:'appendText',pageNumber:1,x:24,y,text});
    await append(start,85);
    await send({operation:'batch',edits:payloads.map((data,n)=>({operation:'addAttachment',filename:'entry-'+n+'.txt',
      contentType:'text/plain',dataBase64:data.toString('base64')}))});
    await append(end,55);
    assert.deepEqual(readFileSync(path),sample(name));
    await runner.close();
    execFileSync(process.execPath,[fileURLToPath(import.meta.url)],{
      env:{...process.env,MOKREW_PDF_REPLAY_INPUTS:JSON.stringify({root,id,workspace,path})},timeout:60000});
    execFileSync(verifier,['-c',
      'import pikepdf,sys;d=pikepdf.Pdf.open(sys.argv[1],attempt_recovery=False);assert sorted(a.get_file().read_bytes() for a in d.attachments.values())==[b"First test input",b"Second test input"]',path]);
  } finally {
    await runner.close().catch(()=>{});
    if(previous===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
