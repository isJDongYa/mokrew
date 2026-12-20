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
const report = { tree:build, results:[] };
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

async function run(code,name){
  const folder=join(root,code);
  fs.mkdirSync(folder);
  const source=join(folder,name),occupied=join(folder,'reserved.pptx');
  const race=join(folder,'race.pptx'),dest=join(folder,'new.pptx');
  const owner=read(name),other=read('pptx-05-hidden-slides-and-notes.pptx');
  fs.writeFileSync(source,owner,{flag:'wx'});fs.writeFileSync(occupied,other,{flag:'wx'});
  const log={code,name,source:sha(owner),occupied:sha(other),events:[]};report.results.push(log);
  const {id:workspace}=await runtime.dispatch('workspace.add',{path:folder});
  const {id}=await runtime.dispatch('document.open',{workspace,path:source});
  const call=(what,data={})=>runtime.dispatch('document.'+what,{id,...data});
  await call('mode',{edit:true});
  const native=provider.get(id).native;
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
  const old=archive(owner),updated=archive(bytes);
  assert.deepEqual([...updated.keys()].sort(),[...old.keys()].sort());
  const changed=[...updated].filter(([p,v])=>Buffer.compare(v,old.get(p))).map(([p])=>p);
  assert.deepEqual(changed,[initial.partPath]);
  log.saved={revision:saved.revision,cursor:saved.cursor,sha256:sha(bytes),changed,unchanged:old.size-changed.length};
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

for (const [code,name] of [
  ['P046','pptx-01-operations-briefing.pptx'],
  ['P115','pptx-70-large-composite-geometry.pptx'],
]) test(code + ' rejects occupied and racing save targets while preserving undo, redo and clean saves',
  () => run(code,name));
