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
// Instrument an isolated built Host. Existing user files are never opened in
// edit mode. All destinations, including the racing writer, live in a fresh copy.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { basename, join } from 'node:path';
import { after, test } from 'node:test';
import { installed } from '../document-check.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { installPptxSaveProbe, observePptxSave } from '../pptx-save-probes.mjs';
import { decks, session } from './support/deck.mjs';

const { build, read, output:root } = decks('occupied-save-as');
const hash = file => sha(fs.readFileSync(file));
const report = { tree:build, results:[], textRoutes:[], copies:[] };
installPptxSaveProbe();
const { RunningTree } = await installed('tree/dist/startup.js');
const { createPptxDocumentSession:open } = await session();
const { readOoxmlArchive:archive } = await installed('document/dist/opc/opc/package.js');
const runtime=new RunningTree(join(root,'runtime'));
const service=runtime.tree.startById('mokrew.documents');
const provider=runtime.tree.startById('mokrew.document.pptx');

after(async () => {
  await runtime.close();
  fs.writeFileSync(join(root,'report.json'),JSON.stringify(report,null,2)+'\n');
});

async function stageDeck(folder,name,edit=true){
  fs.mkdirSync(folder);
  const source=join(folder,name),owner=read(name);
  fs.writeFileSync(source,owner,{flag:'wx'});
  const {id:workspace}=await runtime.dispatch('workspace.add',{path:folder});
  async function attach(edit=true){
    const {id}=await runtime.dispatch('document.open',{workspace,path:source});
    const call=(what,data={})=>runtime.dispatch('document.'+what,{id,...data});
    if(edit)await call('mode',{edit:true});
    return {source,owner,call,native:provider.get(id).native,attach};
  }
  return attach(edit);
}

function checkArchive(owner,bytes,part,allowOriginal=false){
  const old=archive(owner,{packIri:true}),updated=archive(bytes,{packIri:true});
  assert.deepEqual([...updated.keys()].sort(),[...old.keys()].sort());
  const changed=[...updated].filter(([p,v])=>Buffer.compare(v,old.get(p))).map(([p])=>p);
  if(!allowOriginal||changed.length)assert.deepEqual(changed,[part]);
  return {changed,unchanged:old.size-changed.length};
}

async function run(code,name){
  const folder=join(root,code);
  const {source,owner,call,native}=await stageDeck(folder,name);
  const occupied=join(folder,'reserved.pptx'),race=join(folder,'race.pptx'),dest=join(folder,'new.pptx');
  const other=read('pptx-05-hidden-slides-and-notes.pptx');
  fs.writeFileSync(occupied,other,{flag:'wx'});
  const log={code,name,source:sha(owner),occupied:sha(other),events:[]};report.results.push(log);
  const slide=()=>native.ast().presentation.slides[0];
  const initial=slide(),state=await call('status');
  await call('command',{revision:state.revision,command:{kind:'presentation.setSlideHidden',slideId:initial.id,hidden:!initial.hidden}});
  const dirty=await call('status'),edited=native.ast();
  assert.ok(dirty.dirty&&dirty.canUndo);
  const save=async(label,path,error,compile,revision=dirty.revision)=>{
    const event={label,name:basename(path),revision,stages:[]};log.events.push(event);
    const probe=observePptxSave(service,path,event,performance.now());
    if(label==='race'){
      const files=service.files;
      let injected=false;
      service.files={...files,existsSync(file){
        const exists=files.existsSync(file);
        if(file===race&&!injected&&!exists){
          // Put a real file in the gap between the first check and publication.
          fs.writeFileSync(file,other,{flag:'wx'});injected=true;
        }
        return exists;
      }};
    }
    try{
      const operation=call('save',{path,revision});
      if(error){
        const reason=await operation.then(()=>null,err=>err);
        assert.ok(reason,'expected rejection');event.rejected=reason.message;
        assert.match(reason.message,error);
      }else await operation;
    }finally{probe.close()}
    event.stages=event.stages.map(stage=>stage.name);
    const invoked=key=>event.stages.includes(key);
    assert.equal(invoked('serializePackage'),compile,label+' compilation');
    if(error){
      assert.ok(!invoked('atomic')&&!invoked('acceptSaved'),label);
      assert.strictEqual(native.ast(),edited);
      assert.deepEqual(await call('status'),dirty);
      assert.equal(hash(source),log.source);assert.equal(hash(occupied),log.occupied);
    }
    if(!error&&compile)assert.ok(invoked('atomic')&&invoked('acceptSaved')&&invoked('fsync'));
  };
  await save('stale',occupied,/版本已变化/u,false,state.revision);
  const wrong=join(folder,'reserved.potx');fs.writeFileSync(wrong,other,{flag:'wx'});
  await save('extension',wrong,/相同格式/u,false);
  for(let i=0;i<3;i++)await save('occupied-'+i,occupied,/另存目标已存在/u,false);
  await save('race',race,/另存目标已存在/u,true);
  assert.equal(hash(race),log.occupied);
  await call('command',{direction:'undo',revision:dirty.revision});assert.equal(slide().hidden,initial.hidden);
  await call('command',{direction:'redo',revision:(await call('status')).revision});assert.strictEqual(native.ast(),edited);
  await save('fresh',dest,null,true,(await call('status')).revision);
  const saved=await call('status');
  assert.equal(saved.path,dest);assert.equal(saved.dirty,false);assert.equal(saved.cursor,dirty.cursor);
  assert.equal(hash(dest),saved.version);
  await save('same-clean',dest,null,false,saved.revision);
  assert.deepEqual(await call('status'),saved);
  const bytes=fs.readFileSync(dest),cold=open(dest,bytes);
  try{assert.equal(cold.ast().presentation.slides[0].hidden,!initial.hidden)}finally{cold.close()}
  const {changed,unchanged}=checkArchive(owner,bytes,initial.partPath);
  log.saved={revision:saved.revision,cursor:saved.cursor,sha256:sha(bytes),changed,unchanged};
  await call('command',{direction:'undo',revision:saved.revision});
  await save('same-dirty',dest,null,true,(await call('status')).revision);
  const reverted=open(dest,fs.readFileSync(dest));
  try{assert.equal(reverted.ast().presentation.slides[0].hidden,initial.hidden)}finally{reverted.close()}
  assert.equal(sha(read(name)),log.source);assert.equal(hash(source),log.source);
  assert.equal(hash(occupied),log.occupied);assert.equal(hash(wrong),log.occupied);
  assert.ok(!fs.readdirSync(folder).some(n=>n.endsWith('.tmp')));
  await call('discard');log.ok=true;
  assert.equal(log.events.length,9);
}

async function saveText(code,name,index,route){
  const folder=join(root,code+'-'+route);
  const {source,owner,call,native}=await stageDeck(folder,name);
  const copy=route==='copy',inPlace=route==='in-place';
  const target=inPlace?source:join(folder,'result.pptx');
  const page=doc=>doc.ast().presentation.slides[index];
  const text=doc=>page(doc).elements.find(el=>el.id==='2').textBody.paragraphs[0].runs[0].text;
  const {id:slideId,partPath}=page(native),expected=text(native),replacement='v'+expected;
  const {revision}=await call('status');
  await call('command',{revision,command:{kind:'presentation.setShapeTextCharacters',slideId,shapeId:'2',
    replacements:[{paragraphIndex:0,runIndex:0,expected,text:replacement}]}});
  const before=await call('status'),edited=native.ast();
  assert.ok(before.dirty&&before.revision>revision);
  assert.equal(text(native),replacement);
  assert.ok(edited.dirtyFields['pptx:shape:'+slideId+':2'].includes('nativeTextBody'));
  if(route==='save-as'){
    const occupied=join(folder,'occupied.pptx');
    fs.writeFileSync(occupied,owner,{flag:'wx'});
    await assert.rejects(call('save',{revision:before.revision,path:occupied}),/另存目标已存在/u);
    assert.strictEqual(native.ast(),edited);
    assert.deepEqual(await call('status'),before);
    assert.equal(hash(occupied),sha(owner));
  }
  const event={code,route,source:sha(owner),stages:[]};
  report.textRoutes.push(event);
  const probe=observePptxSave(service,target,event,performance.now());
  try{
    await call('save',{revision:before.revision,...(inPlace?{}:{path:target}),...(copy?{copy:'pptx-copy'}:{})});
  }finally{probe.close()}
  event.stages=event.stages.map(stage=>stage.name);
  for(const stage of ['serializePackage','atomic','fsync',inPlace?'renameSync':'linkSync'])assert.ok(event.stages.includes(stage),stage);
  assert.equal(event.stages.includes('acceptSaved'),!copy);
  const saved=await call('status');
  assert.equal(saved.path,copy?source:target);
  assert.equal(saved.dirty,copy);
  assert.equal(native.state().dirty,copy);
  assert.strictEqual(native.ast(),edited);
  const bytes=fs.readFileSync(target);
  Object.assign(event,{output:sha(bytes),dirty:saved.dirty,...checkArchive(owner,bytes,partPath)});
  const cold=open(target,bytes);
  try{
    assert.equal(page(cold).id,slideId);
    assert.equal(text(cold),replacement);
    assert.equal(cold.undo(),false);
  }finally{cold.close()}
  await call('command',{direction:'undo',revision:saved.revision});
  assert.equal(text(native),expected);
  await call('command',{direction:'redo',revision:(await call('status')).revision});
  assert.equal(text(native),replacement);
  assert.equal((await call('status')).dirty,copy);
  assert.equal(hash(target),event.output);
  if(!inPlace)assert.equal(hash(source),event.source);
  assert.equal(sha(read(name)),event.source);
  await call('discard');
  event.ok=true;
}

async function checkVisibilitySaves(code,name){
  const folder=join(root,code+'-visibility');
  let {source,owner,call,native,attach}=await stageDeck(folder,name,false);
  const log={code,source:sha(owner),events:[]};
  report.copies.push(log);
  const revision=async()=>(await call('status')).revision;
  const first=()=>native.ast().presentation.slides[0];
  const original=!!first().hidden;
  const change=async hidden=>call('command',{revision:await revision(),command:{
    kind:'presentation.setSlideHidden',slideId:first().id,hidden}});
  const check=async dirty=>{
    assert.equal((await call('status')).dirty,dirty);
    assert.equal(native.state().dirty,dirty);
  };
  const audit=(path,hidden)=>{
    const bytes=fs.readFileSync(path),cold=open(path,bytes);
    try{
      const page=cold.ast().presentation.slides[0];
      assert.equal(!!page.hidden,hidden);
      checkArchive(owner,bytes,page.partPath,hidden===original);
    }finally{cold.close()}
  };
  const save=async(label,options={},failure)=>{
    const target=options.path??source;
    const event={label,stages:[]};log.events.push(event);
    const probe=observePptxSave(service,target,event,performance.now(),failure);
    try{
      const operation=call('save',{revision:await revision(),...options});
      if(failure){
        await assert.rejects(operation,{code:failure==='partial'?'ENOSPC':'EACCES'});
        assert.ok(probe.hit());
      }else return await operation;
    }finally{
      probe.close();
      event.stages=event.stages.map(item=>item.name);
      if(!failure&&event.stages.includes('atomic')){
        assert.ok(event.stages.includes('fsync'));
        assert.ok(event.stages.includes('renameSync')||event.stages.includes('linkSync'));
      }
    }
  };
  for(const label of ['fresh','same','undone']){
    if(label==='same')await call('mode',{edit:true});
    const prior=native.ast();
    if(label==='same')await change(original);
    if(label==='undone'){
      await change(!original);
      await call('command',{revision:await revision(),direction:'undo'});
    }
    const ready=await call('status'),path=join(folder,label+'.pptx'),previous=native.lastCompilation();
    assert.equal(ready.mode,label==='fresh'?'read':'edit');
    await check(false);
    assert.strictEqual(native.ast(),prior);
    await save(label,{copy:'pptx-copy',path});
    const result=native.lastCompilation();
    if(result!==previous){
      assert.equal(result.archiveMode,'original');
      assert.equal(result.regeneratedCount,0);
      assert.equal(result.reusedCount,archive(owner).size);
    }
    audit(path,original);
    assert.equal(hash(path),log.source);
    assert.equal(hash(source),log.source);
    assert.strictEqual(native.ast(),prior);
    assert.deepEqual(await call('status'),ready);
    await check(false);
  }
  if(code==='P046'){
    for(const failure of ['partial','replace']){
      await change(!original);
      const pending=native.ast();
      await save('fail-'+failure,{},failure);
      await check(true);
      assert.equal(hash(source),log.source);
      assert.equal(!!first().hidden,!original);
      assert.strictEqual(native.ast(),pending);
      assert.ok(!fs.readdirSync(folder).some(n=>n.endsWith('.tmp')));
      audit(source,original);
      await save('retry-'+failure);
      await check(false);
      audit(source,!original);
      if(failure==='partial'){
        await call('discard');
        fs.writeFileSync(source,owner);
        ({native,call}=await attach());
      }
    }
    await save('already-clean');
    await check(false);
    audit(source,!original);
    fs.writeFileSync(source,owner);
    await assert.rejects(save('external-while-clean'),/磁盘文件已外部修改/u);
    assert.equal(hash(source),log.source);
    await call('discard');
    ({native,call}=await attach());
    await change(!original);
    const copy={path:join(folder,'existing.pptx'),copy:'pptx-copy'};
    fs.writeFileSync(copy.path,owner,{flag:'wx'});
    const {existingVersion}=await save('confirm-copy',copy);
    assert.ok(existingVersion);
    assert.equal(hash(copy.path),log.source);
    await save('replace-copy',{...copy,overwriteVersion:existingVersion});
    await check(true);
    assert.equal((await call('status')).path,source);
    audit(copy.path,!original);
    const path=join(folder,'written.pptx');
    await save('save-as',{path});
    await check(false);
    assert.equal((await call('status')).path,path);
    audit(path,!original);
    assert.equal(hash(source),log.source);
  }
  await call('discard');
  ({native,call}=await attach());
  for(let i=0;i<(code==='P115'?4:1);i++){
    const hidden=!first().hidden;
    await change(hidden);
    await save('round-'+i);
    await check(false);
    await call('discard');
    ({native,call}=await attach());
    assert.equal(!!first().hidden,hidden);
    await check(false);
    audit(source,hidden);
  }
  await call('discard');
  assert.equal(sha(read(name)),log.source);
  log.ok=true;
}

for (const [code,name,index] of [
  ['P046','pptx-01-operations-briefing.pptx',0],
  ['P115','pptx-70-large-composite-geometry.pptx',2],
]){
  test(code+' rejects occupied and racing save targets while preserving undo, redo and clean saves',
    ()=>run(code,name));
  test(code+' clean copies and edits retain exact disk, history and retry semantics',
    ()=>checkVisibilitySaves(code,name));
  for(const route of ['in-place','save-as','copy'])test(code+' '+route+' preserves the text edit, session ownership and history',
    ()=>saveText(code,name,index,route));
}
