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
import { tree } from './document-check.mjs';
// Run from a built format worktree with <format> and the 417 fixture directory.
// Only this test's child processes exit abruptly, and only disposable copies are edited.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, statSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [format,folder,phase,dir]=process.argv.slice(2);
const name={docx:'D417.docx',xlsx:'X417.xlsx',pptx:'P417.pptx',pdf:'R417.pdf'}[format];
assert.ok(name);
const root=realpathSync('tmp/arch07');
const out=dir ?? mkdtempSync(join(root,'recovery-'));
assert.ok(out.startsWith(root+'/recovery-') && realpathSync(out)===out);
const project=join(out,'project'), path=join(project,name);
const input=join(folder,name);
const sha=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const write=(key,value)=>writeFileSync(join(out,key+'.json'),JSON.stringify(value,null,2)+'\n');
const json=key=>JSON.parse(readFileSync(join(out,key+'.json'),'utf8'));
const file=()=>({sha:sha(path),ino:statSync(path).ino,mtime:statSync(path).mtimeMs});
const marker=format==='docx'?'419':'4172';
if (!phase) {
  console.log(out);
  mkdirSync(project);
  copyFileSync(input,path);
  const original=sha(input);
  for (const [stage,expected] of [['draft',41],['publish',42],['confirm',0],['repeat',0]]) {
    const child=spawnSync(process.execPath,[process.argv[1],format,resolve(folder),stage,out],{stdio:'inherit',timeout:150000});
    assert.equal(child.status,expected,stage+' exit '+(child.error?.message ?? child.signal ?? child.status));
    assert.equal(sha(input),original);
    console.log(stage,'verified',file().sha);
  }
  assert.deepEqual(json('confirm').file,json('repeat').file);
  write('verified',{original,output:sha(path),build:sha(join(tree,'tree-lock.json'))});
} else {
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=project;
  const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
  const app=new RunningTree(join(out,'state'));
  const workspace=(await app.dispatch('workspace.add',{path:project})).id;
  const id=phase==='draft'?(await app.dispatch('document.open',{workspace,path})).id:json('draft').id;
  const call=(op,args={})=>app.dispatch('document.'+op,{id,workspace,...args});
  const status=()=>call('status');
  const read=async(scope={},disk=false)=>{
    let r=await app.dispatch('tool.invoke',{workspace,name:'document_read',input:{...(disk?{path}:{id}),...scope}});
    if (r.detailResource) r=JSON.parse(app.resources.bytes(r.detailResource).toString('utf8'));
    assert.equal(r.ok,true,r.text);
    return (r.value ?? JSON.parse(r.text)).content;
  };
  async function inspect(expected,disk=false) {
    let value,control,command,selection;
    if (format==='docx') {
      const overview=(await read({},disk)).word;
      const paragraphId=overview.firstEditablePosition.paragraphId;
      const paragraph=(await read({word:{scope:'paragraph',id:paragraphId}},disk)).word;
      selection=paragraph;
      value=paragraph.text;
      control={header:overview.items[0].headers[0].preview,prefix:paragraph.runs[0].text};
      command={kind:'word.editTextSelection',paragraphId,startOffset:8,endOffset:9,text:'9'};
    } else if (format==='xlsx') {
      const sheet=(await read({},disk)).xlsx.items[0].id;
      const get=async cell=>(await read({xlsx:{scope:'cell',sheetId:sheet,cell}},disk)).xlsx.cell;
      const a=await get('A1'),b=await get('B1');
      selection={a,b};
      value=String(a.value);
      assert.equal(b.value,a.value+1);
      control={formula:b.formula.text,sibling:(await get('A2')).value};
      command={kind:'sheet.setCell',sheet,cell:'A1',value:4172};
    } else if (format==='pptx') {
      const slide=(await read({pptx:{scope:'slide',page:1}},disk)).pptx;
      selection=slide.shapes.items;
      value=selection.find(s=>s.name==='Native marker').text;
      control=selection.slice(1).map(s=>[s.shapeId,s.name,s.position??null]);
      command={kind:'presentation.replaceText',slideId:slide.slide.slideId,search:'ALPHA 417',replacement:'ALPHA 4172'};
    } else {
      selection=(await read({pdf:{scope:'text'}},disk)).items;
      value=selection[0].text;
      control=selection[1].text;
      command={kind:'pdf.replaceText',pageNumber:1,target:selection[0].editTarget,text:'ALPHA 4172'};
    }
    assert.equal(value,format==='xlsx'?expected:'ALPHA '+expected);
    assert.ok(control);
    return {value,control,command,selection};
  }
  const owner=app.tree.startById('mokrew.documents');
  const entry=()=>owner.store.read().documents.find(item=>item.id===id);
  if (phase==='draft') {
    const before=await inspect('417');
    const mode=await call('mode',{edit:true});
    await call('command',{command:before.command,revision:mode.revision});
    const live=await inspect(marker);
    assert.deepEqual(live.control,before.control);
    const state=await status();
    assert.ok(state.dirty);
    assert.equal(state.cursor,1);
    assert.equal(sha(path),sha(input));
    write('draft',{id,state,file:file(),schema:entry().schema,before,live});
    process.exit(41);
  }
  const snapshot=json('draft');
  const live=await inspect(marker);
  assert.deepEqual(live.control,snapshot.before.control);
  const state=await status();
  if (phase==='publish') {
    assert.equal(state.dirty,true);
    assert.equal(state.historyNode,snapshot.state.historyNode);
    assert.equal(state.cursor,1);
    assert.deepEqual(file(),snapshot.file);
    write('replayed',{id,state,live,file:file()});
    const files=owner.files;
    const names=()=>readdirSync(project).sort();
    const baseline=names();
    const inject=fn=>{owner.files=Object.create(files,{atomicWrite:{value:fn}})};
    // Fail after staging but before replacing the destination, using the real
    // atomic writer's verifier. Check both directory cleanup and cold source.
    const atBoundary=(before,after)=>inject((target,bytes,mode,guard)=>{
      assert.equal(target,path);
      const publish=(staged,identity)=>{
        const staging=names().filter(name=>!baseline.includes(name));
        assert.equal(staging.length,1);
        assert.equal(sha(join(project,staging[0])),createHash('sha256').update(bytes).digest('hex'));
        before();
        guard?.(staged, identity);
        after();
      };
      return files.atomicWrite(target,bytes,mode,publish);
    });
    atBoundary(()=>{},()=>{
      throw Object.assign(new Error('Injected failure before replacement'),{code:'EIO'});
    });
    await assert.rejects(call('save'),/Injected failure before replacement/u);
    owner.files=files;
    assert.deepEqual(names(),baseline);
    assert.deepEqual(file(),snapshot.file);
    assert.deepEqual((await inspect('417',true)).control,live.control);
    assert.equal((await status()).dirty,true);
    assert.equal(entry().pending,undefined);
    write('failure',{file:file(),state:await status(),directory:names(),live:await inspect(marker)});
    const baselineBytes=readFileSync(path);
    const replacement=Buffer.concat([baselineBytes,Buffer.from('external replacement')]);
    atBoundary(()=>files.atomicWrite(path,replacement,0o600),()=>assert.fail('external version reached publication'));
    await assert.rejects(call('save'),error=>{
      write('conflict',{message:error.message,code:error.code,file:file()});
      return /变更|冲突|外部|更改|磁盘/u.test(error.message);
    });
    owner.files=files;
    assert.deepEqual(readFileSync(path),replacement);
    assert.deepEqual(names(),baseline);
    assert.equal(entry().pending,undefined);
    assert.equal((await status()).dirty,true);
    assert.equal((await inspect(marker)).value,live.value);
    files.atomicWrite(path,baselineBytes,0o600);
    // Simulate loss after rename, before the application gets its receipt.
    inject((target,...args)=>{
      files.atomicWrite(target,...args);
      if (target!==path) return;
      const pending=entry().pending;
      assert.equal(pending.path,path);
      assert.equal(pending.hash,sha(path));
      assert.equal(pending.node,snapshot.state.historyNode);
      assert.ok(pending.saveId);
      write('lost',{pending,file:file()});
      process.exit(42);
    });
    await call('save');
    assert.fail('save never reached the receipt boundary');
  }
  assert.ok(['confirm','repeat'].includes(phase));
  assert.equal(state.dirty,false);
  assert.equal(state.version,json('lost').pending.hash);
  assert.deepEqual(file(),json('lost').file);
  assert.equal(state.path,path);
  assert.equal(state.historyNode,state.savedNode);
  assert.equal(entry().pending,undefined);
  assert.equal(owner.store.read().documents.filter(entry=>entry.id===id).length,1);
  assert.deepEqual((await inspect(marker,true)).control,live.control);
  write(phase,{file:file(),live,state});
  if (phase==='repeat' && format==='docx' && process.env.MOKREW_RECOVERY_WORD==='1') {
    const {checkRecoveredWord}=await import('./check-document-recovery-word.mjs');
    await checkRecoveredWord({app,project,workspace,call,status,file,sha,write,out});
  }
  await app.close();
}
