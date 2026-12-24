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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'revision-plans');
// Cross-revision plans must be rejected before allocating numbering IDs or writing edits.
import assert from 'node:assert/strict';
import {after, test} from 'node:test';
import {createHash} from 'node:crypto';
import {mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import { join } from 'node:path';
import {unzipSync} from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { prepareDocxCommand } = await installed('growth.document.docx/dist/engine/docxRuntime/editor/commands.js');
const { editDocxParts } = await installed('growth.document.docx/dist/engine/docxRuntime/editor/transaction.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const root=checkFiles.root;
const source=join(root,'__echoink_document_fixtures__','docx');
const names={
  D016:'docx-09-section-paper-settings.docx', D017:'docx-10-section-columns-and-breaks.docx',
  D030:'docx-19-operating-procedures-numbering.docx',
  D039:'docx-28-auxiliary-relay-original.docx', D040:'docx-28-auxiliary-relay-revised.docx',
  D092:'docx-59-interactive-field-register.docx',
};
const input=id=>readFileSync(join(source,names[id]));
const hash=data=>createHash('sha256').update(data).digest('hex');
const fixtures=Object.fromEntries(Object.entries(names).map(([k,name])=>[k,{name,sha256:hash(input(k))}]));
const log={tree:buildId(),fixtures,lists:[],sections:[],comparison:[],restriction:[]};
const main='word/document.xml';
after(()=>{
  for(const [k,fixture] of Object.entries(fixtures)) assert.equal(hash(input(k)),fixture.sha256);
  {
    mkdirSync(checkFiles.output,{recursive:true});
    writeFileSync(join(checkFiles.output,'plans.json'),JSON.stringify(log,null,2)+'\n');
  }
});
function parts(oldBytes,newBytes) {
  const a=unzipSync(oldBytes),b=unzipSync(newBytes);
  return [...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||hash(a[k])!==hash(b[k])).sort();
}
function cycle(s,command,read) {
  const old=s.ast(),before=s.serialize(),first=read(old.word);
  const receipt=s.apply(command),current=s.ast(),edited=read(current.word);
  assert.notStrictEqual(current,old);
  assert.notDeepEqual(first,edited);
  assert.ok(s.undo());
  assert.strictEqual(s.ast(),old);
  assert.deepEqual(read(s.ast().word),first);
  assert.ok(s.redo());
  assert.strictEqual(s.ast(),current);
  const bytes=s.save(),changed=parts(before,bytes);
  assert.deepEqual([...receipt.changedParts].sort(),changed);
  s.close();
  const reopened=open('reopen.docx',bytes);
  try{
    assert.deepEqual(read(reopened.ast().word),edited);
    assert.equal(reopened.state().dirty,false);
    return {before:hash(before),after:hash(bytes),changed,first,edited};
  }finally{reopened.close()}
}
const numbers=w=>({count:w.numbering.instances.length,labels:w.blocks.slice(4,14).map(p=>p.listMarker?.text??null),
  instances:w.blocks.slice(4,14).map(p=>p.numberingId??null)});

test('WC-031 outdated, detached and cross-session list plans cannot allocate numbering IDs',()=>{
  for(const reason of ['numbering','text','otherSession','detached']){
    const bytes=input('D030'),s=open('list.docx',bytes);
    const startParagraphId=s.ast().word.blocks[9].id;
    const command={kind:'word.editList',action:'restart',startParagraphId,start:7};
    const other=reason==='otherSession'?open('second.docx',bytes):s;
    const planned=prepareDocxCommand(other.ast(),command).writeCommand;
    if(other!==s) other.close();
    assert.equal(planned.kind,'word.applyListEdits');
    assert.equal(planned.edits.length,4);
    if(reason==='numbering') s.apply({...command,start:11});
    if(reason==='text') s.apply({kind:'word.editTextSelection',paragraphId:startParagraphId,startOffset:0,endOffset:1,text:'Z'});
    const before=s.serialize(),snapshot=s.ast(),state=s.state();
    const plan=reason==='detached'?structuredClone(planned):planned;
    assert.throws(()=>editDocxParts(snapshot,readOoxmlArchive(before),plan),/list edit plan is stale or invalid/u);
    assert.throws(()=>s.apply(plan),/word.editList/u);
    assert.strictEqual(s.ast(),snapshot);
    assert.deepEqual(s.state(),state);
    assert.equal(hash(s.serialize()),hash(before));
    assert.throws(()=>{planned.create.starts[0]=2},TypeError);
    assert.throws(()=>{planned.edits[0].paragraphId='other'},TypeError);
    assert.throws(()=>{planned.continuations[0].starts[0]=11},TypeError);
    const result=cycle(s,command,numbers);
    assert.deepEqual(result.changed,[main,'word/numbering.xml']);
    assert.equal(result.edited.count-result.first.count,reason==='numbering'?1:2);
    assert.deepEqual(result.edited.labels.slice(5),['7.','7.A)','i.',null,'3.']);
    assert.deepEqual(result.first.labels.slice(0,5),result.edited.labels.slice(0,5));
    log.lists.push({reason,preflightRejected:true,unchanged:hash(before),...result});
  }
});

function sections(w) {
  const stories=items=>items.map(({type,partPath,inherited})=>[type,partPath,Boolean(inherited)]);
  return {textHash:hash(JSON.stringify(w.blocks.map(b=>[b.id,b.text]))),
    sections:w.sections.map(s=>({start:s.startBlockIndex,end:s.endBlockIndex,
      page:s.pageLayout,headers:stories(s.headers),footers:stories(s.footers)}))};
}
for(const id of ['D016','D017']) test('WC-037 remove just the middle break of '+id,()=>{
  const s=open('middle.docx',input(id)),w=s.ast().word,sectionId=w.sections[1].id;
  const result=cycle(s,{kind:'word.deleteSectionBreak',sectionId},sections);
  const {first,edited}=result;
  assert.deepEqual(result.changed,[main]);
  assert.equal(first.textHash,edited.textHash);
  const [head,left,right,...tail]=first.sections;
  const [unchanged,merged,...after]=edited.sections;
  assert.deepEqual(unchanged,head);
  assert.deepEqual(tail,after);
  assert.deepEqual(merged.page,{...right.page,sectionStart:left.page.sectionStart});
  assert.equal(merged.start,left.start);
  assert.equal(merged.end,right.end);
  for(const role of ['headers','footers']){
    const expected=right[role].map(([type,path,inherited])=>[type,path,
      inherited && !left[role].some(([kind,,linked])=>kind===type&&!linked)]);
    assert.deepEqual(merged[role],expected);
  }
  if(id==='D016') assert.notEqual(left.page.width,right.page.width);
  if(id==='D017') assert.equal(merged.headers.filter(([, ,inherited])=>inherited).length,3);
  log.sections.push({id,sectionId,...result});
});

test('WC-145 and WC-177 both revision guards survive an intervening edit up to the actual merge',async()=>{
  const dir=realpathSync(mkdtempSync(join(tmpdir(),'docx-plans-')));
  const oldHome=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(dir,'home');
  const tree=new RunningTree(join(dir,'runtime'));
  try{
    const project=join(dir,'copies');
    mkdirSync(project);
    const workspace=(await tree.dispatch('workspace.add',{path:project,name:'Compare'})).id;
    const call=(name,input)=>tree.dispatch('document.'+name,{workspace,...input});
    const files=['D039','D040'].map(key=>{
      const path=join(project,names[key]);
      writeFileSync(path,input(key));
      return path;
    });
    const [id,referenceId]=await Promise.all(files.map(async path=>{
      const {id}=await call('open',{path,editor:true});
      await call('mode',{id,edit:true});
      return id;
    }));
    const owner=tree.tree.startById('mokrew.documents');
    const live=id=>tree.tree.startById('mokrew.document.docx').get(id).native;
    const compare=()=>call('preview',{id,referenceId,view:'compare-docx',granularity:'word'});
    const status=()=>call('status',{id});
    const merge=plan=>call('command',{id,revision:plan.document.revision,
      command:{kind:'word.mergeComparison',referenceId,originalRevision:plan.document.revision,
        referenceRevision:plan.reference.revision,ids:plan.content.changes.filter(item=>item.before==='07:30'||item.kind==='run-format').map(item=>item.id),
        granularity:'word'}});
    const change=peer=>call('command',{id:peer,command:{kind:'word.editTextSelection',
      paragraphId:live(peer).ast().word.blocks[0].id,startOffset:0,endOffset:0,text:'A'}});
    const original=await compare();
    for(const reason of ['editedReference','undoReference','referenceDuringCommit','editedOriginal']){
      const plan=reason==='undoReference'?original:await compare();
      const prepare=owner.legacyEdit;
      if(reason==='editedReference')await change(referenceId);
      if(reason==='undoReference')await call('command',{id:referenceId,direction:'undo'});
      if(reason==='editedOriginal')await change(id);
      let intervened=false;
      if(reason==='referenceDuringCommit'){
        // Force a reference edit after comparison returned and before native.apply.
        owner.legacyEdit=async function(...args){
          const prepared=await prepare.apply(this,args);
          if(prepared.kind==='word.applyComparisonEdits'){
            await change(referenceId);
            intervened=true;
          }
          return prepared;
        };
      }
      const before=await status(),snapshot=live(id).ast();
      try{
        await assert.rejects(merge(plan),/版本|重新比对|revision/u);
      }finally{owner.legacyEdit=prepare}
      if(reason==='referenceDuringCommit')assert.ok(intervened);
      assert.strictEqual(live(id).ast(),snapshot);
      assert.deepEqual(await status(),before);
      log.comparison.push({reason,original:plan.document.revision,actual:before.revision,
        reference:plan.reference.revision,current:(await call('status',{id:referenceId})).revision,rejected:true});
      if(intervened)await call('command',{id:referenceId,direction:'undo'});
      if(reason==='editedOriginal')await call('command',{id,direction:'undo'});
    }
    await call('command',{id,command:{kind:'word.setTrackChanges',enabled:true}});
    const tracking=live(id).serialize();
    assert.deepEqual(parts(input('D039'),tracking),['word/settings.xml']);
    const plan=await compare(),base=live(id).ast(),before=await status();
    const receipt=await merge(plan);
    const changed=live(id).ast(),after=await status();
    assert.equal(after.cursor,before.cursor+1);
    assert.equal(after.revision,before.revision+1);
    assert.deepEqual(receipt.change.changedParts,[main]);
    assert.equal(owner.store.read().documents.find(d=>d.id===id).history.at(-1).kind,'word.applyComparisonEdits');
    const inspect=native=>{
      const revisions=native.ast().word.revisions.filter(r=>r.id!=='278').map(r=>[r.type,r.author,r.text]);
      assert.deepEqual(revisions.map(r=>r[0]),['delete','insert','run-format']);
      assert.ok(revisions.every(r=>r[1]===names.D040));
      const final=native.preview({reviewMode:'final'}).word;
      const line=final.blocks.find(p=>p.id==='word:para:28A00005');
      assert.match(line.text,/08:15, then file the blue witness sheet/u);
      assert.ok(line.runs.find(r=>r.text==='08:15').bold);
      const formatted=final.blocks.find(p=>p.id==='word:para:28A0000C').runs.find(r=>r.text==='Incoming operator initials');
      assert.ok(formatted.bold&&formatted.italic);
      return revisions;
    };
    const revisions=inspect(live(id));
    await call('command',{id,direction:'undo'});
    assert.strictEqual(live(id).ast(),base);
    await call('command',{id,direction:'redo'});
    assert.strictEqual(live(id).ast(),changed);
    assert.deepEqual(inspect(live(id)),revisions);
    await call('save',{id});
    await call('discard',{id});
    const output=readFileSync(files[0]);
    assert.deepEqual(parts(tracking,output),[main]);
    assert.deepEqual(parts(input('D039'),output),[main,'word/settings.xml']);
    assert.deepEqual(readFileSync(files[1]),input('D040'));
    const fresh=await call('open',{path:files[0],editor:true});
    assert.deepEqual(inspect(live(fresh.id)),revisions);
    log.comparison.push({trackingChanges:['word/settings.xml'],tracking:hash(tracking),changes:[main],
      revisions,base:before.revision,merged:after.revision,output:hash(output),reopened:true});
  }finally{
    await tree.close();
    if(oldHome===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=oldHome;
    rmSync(dir,{recursive:true,force:true});
  }
});

const restrict={kind:'word.setDocumentProtection',protection:{edit:'readOnly',enforcement:true,formatting:false}};
const release={kind:'word.setDocumentProtection',protection:null};
const isLimited=s=>s.ast().word.settings.documentProtection?.enforcement===true;
const fieldCache=s=>s.ast().word.fields.map(({id,instruction,result})=>({id,instruction,result}));

test('RV-12 field and paragraph drafts belong to the original editing revision, including across undo and save',()=>{
  const file='D092';
  const bytes=input(file);
  const s=open(names[file],bytes);
  const original=s.ast(),initial=fieldCache(s);
  const ask=initial.find(f=>f.instruction.startsWith('ASK '));
  const edit={kind:'word.insertParagraph',text:'Draft before settings change'};
  const answer={kind:'word.answerFieldPrompt',fieldId:ask.id,answer:'下一轮交接'};
  const refresh={kind:'word.refreshFields',now:'2026-07-31T16:30:00.000Z',timeZone:'Asia/Shanghai',locale:'zh-CN'};
  const update={kind:'document.batch',commands:[answer,refresh]};
  const draft=s.plan(edit),form=s.plan(update),beforeUndo=s.plan(answer);
  assert.ok(draft.ast().word.blocks.some(p=>p.text===edit.text));
  assert.equal(form.ast().word.fields.filter(f=>f.result===answer.answer).length,3);
  assert.strictEqual(s.ast(),original);
  const unchanged=(session,label,run,pattern)=>{
    const ast=session.ast(),state=session.state(),saved=hash(session.serialize());
    let reason;
    assert.throws(run,e=>{reason=e.message;return pattern instanceof RegExp?pattern.test(reason):e.code===pattern});
    assert.strictEqual(session.ast(),ast);assert.deepEqual(session.state(),state);
    assert.equal(hash(session.serialize()),saved);
    log.restriction.push({file,label,revision:state.revision,cursor:state.cursor,dirty:state.dirty,reason});
  };
  s.apply(restrict);
  const limited=s.ast();
  assert.ok(isLimited(s));assert.deepEqual(fieldCache(s),initial);
  unchanged(s,'paragraph preview',()=>draft.confirm(),'docx-revision-conflict');
  unchanged(s,'field update preview',()=>form.confirm(),'docx-revision-conflict');
  assert.ok(s.undo());assert.strictEqual(s.ast(),original);
  unchanged(s,'prior field preview after undo',()=>beforeUndo.confirm(),'docx-revision-conflict');
  assert.ok(s.redo());assert.strictEqual(s.ast(),limited);
  const denied=/protected|read.only|保护|只读|允许编辑/u;
  unchanged(s,'answer while read-only',()=>s.apply(answer),denied);
  unchanged(s,'refresh while read-only',()=>s.apply(refresh),denied);
  const saved=s.save();
  assert.deepEqual(parts(bytes,saved),['word/settings.xml']);
  s.close();
  const cold=open(names[file],saved);
  assert.ok(isLimited(cold));assert.deepEqual(fieldCache(cold),initial);
  assert.equal(cold.undo(),false);
  unchanged(cold,'reopened restricted document',()=>cold.apply(edit),denied);
  const prior=cold.ast();
  cold.apply(release);
  const again=cold.plan(update);
  assert.ok(cold.undo());assert.strictEqual(cold.ast(),prior);assert.ok(isLimited(cold));
  unchanged(cold,'preview after restoring restriction',()=>again.confirm(),'docx-revision-conflict');
  assert.ok(cold.redo());assert.equal(isLimited(cold),false);
  const result=cycle(cold,update,w=>w.fields.map(f=>f.result));
  assert.equal(result.edited.filter(text=>text===answer.answer).length,3);
  log.restriction.push({file,protectedCopy:hash(saved),releaseAndUpdate:result});
});

test('RV-12 comparison and undo requests follow changes to the editing state on the working copy',async()=>{
  const home=realpathSync(mkdtempSync(join(tmpdir(),'docx-setting-history-')));
  const old=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(home,'home');
  const tree=new RunningTree(join(home,'runtime'));
  try{
    const folder=join(home,'copies');
    mkdirSync(folder);
    const workspace=(await tree.dispatch('workspace.add',{path:folder,name:'Editing state'})).id;
    const call=(name,args)=>tree.dispatch('document.'+name,{workspace,...args});
    const activate=async key=>{
      const path=join(folder,names[key]);
      writeFileSync(path,input(key));
      const {id}=await call('open',{path,editor:true});
      await call('mode',{id,edit:true});
      return id;
    };
    const id=await activate('D039'),referenceId=await activate('D040');
    const native=tree.tree.startById('mokrew.document.docx').get(id).native;
    const status=()=>call('status',{id});
    const diff=()=>call('preview',{id,referenceId,view:'compare-docx',granularity:'word'});
    const makeMerge=plan=>({kind:'word.mergeComparison',referenceId,originalRevision:plan.document.revision,
      referenceRevision:plan.reference.revision,granularity:'word',
      ids:plan.content.changes.filter(c=>c.before==='07:30'||c.kind==='run-format').map(c=>c.id)});
    const reject=async(label,args,pattern)=>{
      const before=await status(),ast=native.ast(),bytes=hash(native.serialize());
      let reason;
      await assert.rejects(call('command',{id,...args}),e=>{reason=e.message;return pattern.test(reason)});
      assert.strictEqual(native.ast(),ast);
      assert.deepEqual(await status(),before);
      assert.equal(hash(native.serialize()),bytes);
      log.restriction.push({file:'D039',label,revision:before.revision,cursor:before.cursor,dirty:before.dirty,reason});
    };
    await call('command',{id,command:{kind:'word.setTrackChanges',enabled:true}});
    const before=await status(),base=native.ast(),proposal=makeMerge(await diff());
    assert.ok(proposal.ids.length);
    await call('command',{id,revision:before.revision,command:restrict});
    assert.ok(isLimited(native));
    const conflict=/版本|重新比对|revision/u;
    await reject('old comparison',{command:proposal},conflict);
    await reject('old undo',{revision:before.revision,direction:'undo'},conflict);
    const limited=await status();
    await call('command',{id,direction:'undo',revision:limited.revision});
    assert.strictEqual(native.ast(),base);
    await reject('old comparison after current undo',{command:proposal},conflict);
    await reject('old redo',{revision:limited.revision,direction:'redo'},conflict);
    await call('command',{id,direction:'redo',revision:(await status()).revision});
    assert.ok(isLimited(native));
    await call('save',{id});
    const path=join(folder,names.D039);
    const saved=readFileSync(path);
    assert.deepEqual(parts(input('D039'),saved),['word/settings.xml']);
    await call('discard',{id});
    const {id:fresh}=await call('open',{path,editor:true});
    const cold=tree.tree.startById('mokrew.document.docx').get(fresh).native;
    assert.ok(isLimited(cold));assert.equal((await call('status',{id:fresh})).dirty,false);
    assert.deepEqual(readFileSync(join(folder,names.D040)),input('D040'));
    log.restriction.push({file:'D039',saved:hash(saved),reopened:true,changed:parts(input('D039'),saved)});
  }finally{
    await tree.close();
    if(old===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=old;
    rmSync(home,{force:true,recursive:true});
  }
});
