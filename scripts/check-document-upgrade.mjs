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
// Start the old installed runtime, interrupt a dirty draft and recover it with the new delivery.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, statSync, writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';

const [previous,phase,area]=process.argv.slice(2);
const installed=realpathSync(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const root=realpathSync('tmp/arch07');
const read=path=>JSON.parse(readFileSync(path,'utf8'));
const out=area ?? mkdtempSync(join(root,'upgrade-'));
assert.ok(out.startsWith(root+'/upgrade-') && realpathSync(out)===out);
const write=(key,obj)=>writeFileSync(join(out,key+'.json'),JSON.stringify(obj,null,2)+'\n');
const ui=read(process.env.MOKREW_SESSION_EVIDENCE);
const fmt=ui.name.split('.').pop();
const name={docx:'D417.docx',xlsx:'X417.xlsx',pptx:'P417.pptx',pdf:'R417.pdf'}[fmt];
const fixture=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__',fmt,ui.name);
const project=join(out,'workspace'),path=join(project,name);
const digest=data=>createHash('sha256').update(data).digest('hex');
const file=p=>digest(readFileSync(p));
const lock=base=>file(join(base,'tree-lock.json'));
const draft=()=>read(join(out,'draft.json'));
const original=ui.original;
const command=ui.steps.find(x=>x.step==='agent-transaction').events[0].command;
const target=fmt==='docx'?'ALPHA 419':fmt==='xlsx'?4172:'ALPHA 4172';
const initial=fmt==='xlsx'?417:'ALPHA 417';
if (!phase) {
  console.log(out);
  assert.equal(file(fixture),original);
  assert.equal(ui.build,lock(installed));
  assert.notEqual(ui.build,lock(previous));
  mkdirSync(project);
  copyFileSync(fixture,path);
  for (const [stage,expected] of [['draft',41],['replay',0],['cold',0]]) {
    const child=spawnSync(process.execPath,[process.argv[1],previous,stage,out],
      {stdio:'inherit',timeout:90000});
    assert.equal(child.status,expected,stage+' exit '+(child.error?.message ?? child.signal ?? child.status));
    assert.equal(file(fixture),original);
  }
  const saved=file(path);
  assert.equal(saved,ui.steps.at(-1).output);
  write('verified',{fmt,original,output:saved,before:lock(previous),build:lock(installed),command});
  console.log('verified',fmt,lock(previous).slice(0,9),saved);
} else {
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=project;
  const tree=phase==='draft'?resolve(previous):installed;
  const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
  const app=new RunningTree(join(out,phase==='cold'?'independent':'state'));
  const workspace=(await app.dispatch('workspace.add',{path:project})).id;
  const id=phase==='replay'?draft().id:(await app.dispatch('document.open',{workspace,path})).id;
  const call=(op,args={})=>app.dispatch('document.'+op,{workspace,id,...args});
  const status=()=>call('status');
  const owner=app.tree.startById('mokrew.documents');
  // A recovered tab is loaded on first use. Go through the normal host route.
  await status();
  if (phase!=='draft') await call('preview',{page:1});
  if (phase==='draft') {
    const mode=await call('mode',{edit:true});
    await call('command',{command,revision:mode.revision});
  }
  const state=await status();
  const engine=owner.formatEngine(fmt);
  const entry=()=>owner.store.read().documents.find(d=>d.id===id);
  const source={sha:file(path),mtime:statSync(path).mtimeMs};
  assert.equal(state.dirty,phase!=='cold');
  if (phase!=='cold') {
    assert.equal(state.cursor,1);
    assert.equal(source.sha,original);
  }
  if (phase==='replay') {
    assert.equal(state.revision,draft().state.revision);
    assert.deepEqual(source,draft().source);
  }
  const select=async expected=>{
    const selector={
      docx:{scope:'paragraph',id:'word:para:E0000000'},
      xlsx:{scope:'cell',sheetId:'workbook:sheet:1',cell:'A1'},
      pptx:{scope:'slide',page:1},pdf:{scope:'text',page:1},
    }[fmt];
    const view=(fmt==='docx'?'word':fmt)+'-agent-ast';
    const result=await engine.project(id,{view,selector,snapshotKey:JSON.stringify([id,(await status()).revision])});
    const value=result.word?.text ?? result.xlsx?.cell.value ?? result.pptx?.shapes.items[0].text ?? result.items[0].text;
    assert.equal(value,expected);
    return value;
  };
  const snapshot=JSON.stringify(entry());
  const value=await select(target);
  const options=fmt==='xlsx'?{sheet:'workbook:sheet:1',rowStart:1,columnStart:1,rowCount:2,columnCount:3}:{page:1};
  const preview=await engine.project(id,options);
  const data=JSON.stringify(preview);
  const pageValue=fmt==='docx'?preview.word.blocks[0].text
    :fmt==='xlsx'?preview.rows[0].cells[0].value
    :fmt==='pptx'?preview.presentation.slides[0].elements[0].text
    :preview.pages[0].textItems[0].text;
  assert.equal(pageValue,target);
  if (fmt==='xlsx') assert.deepEqual(preview.rows[0].cells.map(c=>c.value),[4172,4173,8346]);
  write(phase+'-page',preview);
  const page={value:pageValue,keys:Object.keys(preview),bytes:Buffer.byteLength(data),sha:digest(data)};
  if (fmt==='pdf') {
    const image=await engine.render(id,1,new AbortController().signal);
    assert.match(image.mimeType,/^image\//u);
    assert.ok(image.bytes.length>100);
    page.resource={mime:image.mimeType,sha:digest(image.bytes),bytes:image.bytes.length};
    writeFileSync(join(out,phase+'.png'),image.bytes);
  }
  if (phase==='replay') {
    const old=read(join(out,'draft-page.json'));
    const current=JSON.parse(data);
    if (fmt==='pptx') {
      // Runtime-bound snapshot ids can change across processes.
      assert.ok(typeof current.snapshot==='string' && typeof old.snapshot==='string');
      delete old.snapshot;
      delete current.snapshot;
    }
    assert.deepEqual(current,old);
    const defaults={product:'standard',version:'1',platform:'macOS',language:'zh-CN',fonts:'host',purpose:'display'};
    const policy=target=>engine.project(id,{view:'document-policy',target});
    const standard=await policy(defaults);
    const other=await policy({...defaults,product:'alternate-reader',version:'1.0'});
    const restored=await policy(defaults);
    assert.notEqual(standard.key,other.key);
    assert.deepEqual(standard,restored);
    assert.ok(standard.decisions.length);
    await assert.rejects(policy({...defaults,version:''}),/版本|version/);
    assert.equal(digest(JSON.stringify(await engine.project(id,options))),page.sha);
    write('policies',{standard,other,restored});
  }
  await select(target);
  assert.equal(JSON.stringify(entry()),snapshot);
  assert.deepEqual(await status(),state);
  assert.deepEqual({sha:file(path),mtime:statSync(path).mtimeMs},source);
  const result={id,state,source,value,page,unchanged:true};
  if (phase==='draft') {
    write(phase,result);
    process.exit(41);
  }
  assert.equal(value,draft().value);
  if (fmt==='pdf') assert.deepEqual(page.resource,draft().page.resource);
  if (fmt==='docx' || fmt==='xlsx') assert.equal(page.sha,draft().page.sha);
  if (phase==='replay') {
    await call('command',{revision:state.revision,direction:'undo'});
    result.undo=await select(initial);
    await call('command',{revision:(await status()).revision,direction:'redo'});
    result.redo=await select(target);
    await call('save');
    result.saved=await status();
    assert.equal(result.saved.dirty,false);
    assert.equal(result.saved.version,file(path));
  }
  write(phase,result);
  await app.close();
}
