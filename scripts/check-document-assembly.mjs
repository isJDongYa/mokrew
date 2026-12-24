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
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { tmpdir } from 'node:os';
import { installed, buildId, treeLock } from './document-check.mjs';

const fixtures = {docx:'D417.docx',xlsx:'X417.xlsx',pptx:'P417.pptx',pdf:'R417.pdf'};
const formats = Object.keys(fixtures);
const samples = resolve(process.argv[2]);
const root = resolve(process.env.MOKREW_CHECKLIST_SAVED ?? 'dist/test-results');
mkdirSync(root,{recursive:true});
const result = mkdtempSync(join(root,'document-assembly-'));
const project = join(result,'workspace');
mkdirSync(project);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = project;
const sha = data=>createHash('sha256').update(data).digest('hex');
const digest = file=>sha(readFileSync(file));
const json = file=>JSON.parse(readFileSync(file,'utf8'));
const write = (name,data)=>writeFileSync(join(result,name+'.json'),JSON.stringify(data,null,2)+'\n');
// Use the installed selection and lock intact, including for absence checks.
const { selection } = json(treeLock);
assert.equal(digest(treeLock),buildId());
const selected = formats.filter(format=>selection.formats.includes(format));
const missing = formats.filter(format=>!selected.includes(format));
const report = {selection,result,assembly:buildId(),steps:[]};
const record = (event,data)=>{report.steps.push({event,...data}); write('report',report)};
console.log(result);

const { RunningTree } = await installed('tree/dist/startup.js');
const runtime = mkdtempSync(join(tmpdir(), 'mokrew-assembly-'));
const files = Object.fromEntries(formats.map(f=>[f,join(project,fixtures[f])]));
const inputs = {};
for (const f of formats) {
  const sample = join(samples,fixtures[f]);
  copyFileSync(sample,files[f]);
  inputs[f] = digest(sample);
}
record('originals',inputs);
let app,workspace;
async function boot(name) {
  app = new RunningTree(join(runtime,name));
  workspace = (await app.dispatch('workspace.add',{path:project})).id;
}
async function agent(name,input) {
  let reply = await app.dispatch('tool.invoke',{name,workspace,input});
  if (reply.detailResource) reply = JSON.parse(app.resources.bytes(reply.detailResource).toString('utf8'));
  if (!reply.ok) throw new Error(reply.text);
  return reply.value ?? JSON.parse(reply.text);
}
const active = ()=>app.tree.instances().filter(i=>i.id.startsWith('mokrew.document.')).map(i=>i.id).sort();
const open = f=>app.dispatch('document.open',{path:files[f],workspace});
const call = (id,name,args={})=>app.dispatch('document.'+name,{id,workspace,...args});
const number = (f,n)=>f==='docx' ? ['417','419','418'][n] : ['417','4172','4173'][n];

async function read(f,id,label,n) {
  const query = request=>agent('document_read',{id,...request});
  let value,command,detail;
  if (f==='docx') {
    const paragraphId=(await query({})).content.word.firstEditablePosition.paragraphId;
    detail=await query({word:{scope:'paragraph',id:paragraphId}});
    value=detail.content.word.text;
    const startOffset=value.indexOf('41')+2;
    command=x=>({kind:'word.editTextSelection',paragraphId,startOffset,endOffset:startOffset+1,text:number(f,x).slice(-1)});
  } else if (f==='xlsx') {
    const sheet=(await query({})).content.xlsx.items.find(sheet=>sheet.name==='Data').id;
    const cell=cell=>query({xlsx:{scope:'cell',sheetId:sheet,cell}});
    detail=await cell('A1');
    const dependent=await cell('B1');
    assert.equal(dependent.document.revision,detail.document.revision);
    write(f+'-'+label+'-B1',dependent);
    value=String(detail.content.xlsx.cell.value);
    command=x=>({kind:'sheet.setCell',sheet,cell:'A1',value:Number(number(f,x))});
  } else if (f==='pptx') {
    const slide=await query({pptx:{scope:'slide',page:1}});
    const slideId=slide.content.pptx.slide.slideId;
    const {shapeId}=slide.content.pptx.shapes.items.find(item=>item.name==='Native marker');
    detail=await query({pptx:{scope:'shape',slideId,shapeId,snapshot:slide.content.snapshot,detail:true}});
    value=detail.content.pptx.shape.text;
    command=x=>({kind:'presentation.replaceText',slideId,search:value,replacement:value.replace(/417\d?/u,number(f,x))});
  } else {
    detail=await query({pdf:{scope:'text'}});
    const first=detail.content.items[0];
    value=first.text;
    command=x=>({kind:'pdf.replaceText',pageNumber:1,target:first.editTarget,text:value.replace(/417\d?/u,number(f,x))});
  }
  write(f+'-'+label,detail);
  assert.equal(value.match(/41\d+/u)?.[0],number(f,n),String(value));
  const revision=detail.document.revision;
  record(label,{f,id,value,revision,source:detail.source?.kind,sha:digest(files[f])});
  return {command,revision};
}
const keys = state=>({cursor:state.cursor,revision:state.revision,historyNode:state.historyNode,dirty:state.dirty});
async function edit(f,id) {
  await call(id,'mode',{edit:true});
  const before=await call(id,'status');
  const first=await read(f,id,'agent-query',0);
  assert.deepEqual(keys(await call(id,'status')),keys(before));
  const request={id,revision:first.revision,requestId:'edit-'+f,command:first.command(1)};
  const run=input=>agent('document_edit',input);
  await run(request);
  const after=await call(id,'status');
  assert.equal(after.cursor,before.cursor+1);
  await run(request);
  assert.deepEqual(keys(await call(id,'status')),keys(after));
  await assert.rejects(run({...request,command:first.command(2)}),error=>{
    record('reuse-conflict',{f,error:error.message});
    return /请求|标识|冲突|不同|request/iu.test(error.message);
  });
  assert.deepEqual(keys(await call(id,'status')),keys(after));
  await read(f,id,'unpublished',1);
  assert.equal(digest(files[f]),inputs[f]);
  const saved=await call(id,'save',{revision:after.revision});
  assert.equal(saved.dirty,false);
  copyFileSync(files[f],join(result,'saved-'+fixtures[f]));
  const move=async direction=>{
    await call(id,'command',{direction,revision:(await call(id,'status')).revision});
    return call(id,'status');
  };
  assert.equal((await move('undo')).dirty,true);
  await read(f,id,'undo',0);
  assert.equal((await move('redo')).historyNode,saved.historyNode);
  await read(f,id,'redo',1);
  await move('undo');
  const prior=await read(f,id,'old-root',0);
  await call(id,'command',{revision:prior.revision,command:prior.command(2)});
  const branch=await call(id,'status');
  assert.equal(branch.cursor,saved.cursor);
  assert.notEqual(branch.historyNode,saved.historyNode);
  assert.equal(branch.dirty,true);
  assert.equal(branch.canRedo,false);
  await assert.rejects(run({...request,requestId:'stale'}));
  assert.deepEqual(keys(await call(id,'status')),keys(branch));
  await read(f,id,'fork',2);
  record('lineage',{f,saved:keys(saved),branch:keys(branch)});
  // Keep the first saved edit as the cold-open control.
  await call(id,'discard',{revision:branch.revision});
}
// Switch only one format's display target with all four providers live.
async function checkDisplayIsolation(handles) {
  const target={product:'desktop-sheets',platform:'macos',language:'zh-CN',version:'12.1.29182',fonts:'local',purpose:'display'};
  const standard={...target,product:'standard'};
  const engine=f=>app.tree.startById('mokrew.document.'+f);
  const root=f=>engine(f).get(handles[f]).native.ast();
  const roots=Object.fromEntries(formats.map(f=>[f,root(f)]));
  // Exercise the renderer as well as the public AST view. A generic render
  // fallback can lose a format's page route while direct queries still work.
  const presentation=engine('pptx'), id=handles.pptx;
  const signal=new AbortController().signal;
  const beforePage=keys(await call(id,'status'));
  const expected=await presentation.project(id,{view:'pptx-agent-page',selector:{page:1}},signal);
  const rendered=await presentation.render(id,1,signal);
  assert.equal(sha(rendered.bytes),sha(expected.bytes));
  const png=Buffer.from(rendered.bytes);
  assert.deepEqual([png.readUInt32BE(16),png.readUInt32BE(20)],[1280,720]);
  assert.equal(root('pptx'),roots.pptx);
  assert.deepEqual(keys(await call(id,'status')),beforePage);
  writeFileSync(join(result,'presentation-page.png'),png);
  record('presentation-page',{sha:sha(png),width:1280,height:720,revision:beforePage.revision});
  const observe=async()=>Object.fromEntries(await Promise.all(formats.map(async f=>{
    const id=handles[f],state=keys(await call(id,'status'));
    const defaultPolicy=await engine(f).project(id,{view:'document-policy',target:standard});
    const profile=await engine(f).project(id,{view:'document-policy',target});
    assert.equal(root(f),roots[f]);
    return [f,{state,defaultPolicy,profile,original:digest(files[f])}];
  })));
  const before=await observe();
  const windows=[];
  for(const t of [standard,standard,target,target,standard]) {
    const result=await engine('xlsx').project(handles.xlsx,{view:'grid',sheet:'workbook:sheet:1',target:t,
      rowStart:1,columnStart:1,rowCount:10,columnCount:8});
    assert.deepEqual(result.window.target,t);
    windows.push(result.window);
    assert.deepEqual(await observe(),before);
  }
  assert.deepEqual(windows.map(w=>w.cacheHit),[false,true,false,true,false]);
  assert.deepEqual(windows.map(w=>w.functions),['standard','standard','spreadsheet-compatibility-v1','spreadsheet-compatibility-v1','standard']);
  assert.deepEqual(windows[0],windows.at(-1));
  write('display-isolation',{before,windows,after:await observe()});
  const reader={...target,product:'desktop-pdf'};
  const tile={x:71,y:128,width:412,height:136};
  const tiles=[];
  for(const t of [standard,standard,reader,reader,standard]){
    const view=await engine('pdf').project(handles.pdf,{view:'pdf-display-tile',page:1,scale:1.5,tile,target:t});
    const {bytes,...metadata}=view;
    assert.deepEqual(view.target,t);
    assert.deepEqual(view.extent,tile);
    assert.equal(view.revision,roots.pdf.revision);
    assert.equal(Buffer.from(bytes.subarray(1,4)).toString(),'PNG');
    tiles.push({...metadata,sha:createHash('sha256').update(bytes).digest('hex')});
    assert.deepEqual(await observe(),before);
  }
  assert.deepEqual(tiles.map(v=>v.cacheHit),[false,true,false,true,false]);
  assert.deepEqual(tiles[0],tiles.at(-1));
  for (const v of tiles){
    assert.deepEqual(v.transforms,tiles[0].transforms);
    assert.equal(v.sha,tiles[0].sha);
  }
  write('pdf-isolation',{before,tiles,after:await observe()});
  const slideTarget={...target,product:'desktop-slides',fonts:'Courier New'};
  const marker=roots.pptx.presentation.slides[0].elements.find(item=>item.name==='Native marker');
  const samples=[];
  for (const selected of [standard,slideTarget,{...slideTarget,version:'unmeasured'},
    {...slideTarget,fonts:'local'},{...slideTarget,platform:'linux'},{...slideTarget,language:'de-DE'},standard]) {
    const providers={};
    for (const format of formats) {
      const policy=await engine(format).project(handles[format],{view:'document-policy',target:selected});
      assert.deepEqual(policy.target,selected);
      providers[format]=policy.decisions;
      if(format!=='pptx')assert.deepEqual(policy.decisions,before[format].defaultPolicy.decisions);
    }
    const inspect=await engine('pptx').project(handles.pptx,{view:'pptx-agent-ast',target:selected,
      selector:{scope:'layout',page:1,shapeId:marker.id,detail:true,characterLimit:32}});
    const box=inspect.pptx.boxes.items[0];
    assert.ok(box.lines.length && box.characters.items.length);
    samples.push({selected,providers,snapshot:inspect.snapshot,lines:box.lines,characters:box.characters.items});
    assert.deepEqual(await observe(),before);
  }
  assert.equal(new Set(samples.map(s=>s.snapshot)).size,1);
  assert.deepEqual(samples[0],samples.at(-1));
  const rule=(s,name)=>s.providers.pptx.find(d=>d.rule===name);
  assert.deepEqual(samples.map(s=>rule(s,'normal-autofit').basis),
    ['standard','observed','standard','standard','standard','standard','standard']);
  for (const sample of samples) {
    assert.deepEqual(rule(sample,'master-text'),
      {rule:'master-text',behavior:'explicit-run-before-layout-and-master',basis:'document'});
  }
  write('slide-isolation',{before,samples,after:await observe()});
  const wordTarget={...target,product:'desktop-word'};
  const wordSamples=[];
  for(const selected of [standard,wordTarget,{...wordTarget,version:'unmeasured'},
    {...wordTarget,platform:'linux'},{...wordTarget,language:'de-DE'},standard]){
    const providers={};
    for(const format of formats){
      const outcome=await engine(format).project(handles[format],{view:'document-policy',target:selected});
      assert.deepEqual(outcome.target,selected);
      providers[format]=outcome.decisions;
      if(format!=='docx')assert.deepEqual(outcome.decisions,before[format].defaultPolicy.decisions);
    }
    wordSamples.push({selected,providers});
    assert.deepEqual(await observe(),before);
  }
  assert.deepEqual(wordSamples.map(s=>s.providers.docx.find(d=>d.rule==='implicit-digits')?.basis),
    ['standard','observed','standard','standard','standard','standard']);
  assert.deepEqual(wordSamples[0],wordSamples.at(-1));
  write('word-isolation',{before,samples:wordSamples,after:await observe()});
}
try {
  await boot('author');
  assert.deepEqual(active(),[]);
  const handles={};
  for (const f of selected) {
    const {id}=await open(f);
    handles[f]=id;
    const trait='mokrew.document.engine.'+f;
    const bond=app.tree.seed.facts().findLast(b=>b.trait===trait && b.state==='active');
    assert.equal(bond?.provider,'mokrew.document.'+f);
    record('open',{f,id,active:active(),trait,provider:bond.provider,evidence:bond.expression.provider.evidence});
  }
  assert.deepEqual(active(),Object.keys(handles).map(f=>'mokrew.document.'+f).sort());
  if (!missing.length && process.env.MOKREW_CHECK_DISPLAY_TARGET==='1') await checkDisplayIsolation(handles);
  for (const absent of missing) {
    const states = () => Promise.all(selected.map(async f=>keys(await call(handles[f],'status'))));
    const before = await states();
    await assert.rejects(open(absent),error=>{
      record('absent',{format:absent,error:error.message});
      return error.message.includes(absent.toUpperCase()) && /不可用/u.test(error.message);
    });
    assert.deepEqual(await states(),before);
    assert.equal(digest(files[absent]),inputs[absent]);
  }
  if (selected.length) {
    for (const f of selected) await edit(f,handles[f]);
    assert.deepEqual(active(),selected.map(f=>'mokrew.document.'+f).sort());
    await app.close();
    await boot('cold');
    for (const f of selected) {
      const opened=await open(f);
      assert.equal(opened.version,digest(files[f]));
      assert.equal(opened.dirty,false);
      const next=await read(f,opened.id,'cold',1);
      const editing=await call(opened.id,'mode',{edit:true});
      await call(opened.id,'command',{revision:editing.revision,command:next.command(2)});
      await read(f,opened.id,'cold-edit',2);
      record('reopen',{f,sha:opened.version,active:active()});
    }
  }
  for (const f of formats) assert.equal(digest(join(samples,fixtures[f])),inputs[f]);
  report.success=true;
  write('report',report);
  console.log('Installed document engines verified',selected);
} finally {
  try { await app?.close() } finally { rmSync(runtime,{recursive:true,force:true}) }
}
