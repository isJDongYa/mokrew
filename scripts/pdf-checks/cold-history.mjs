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
import { out, verifier, sha, sample, engine } from './support/runtime.mjs';
import { installed } from '../document-check.mjs';
import { readToolResult } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, statSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';

const fixture='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const { RunningTree } = await installed('tree/dist/startup.js');
const text=i=>i?'UPPER '+String(i).padStart(3,'0')+' TIDE LOWER':'UPPER RED TIDE LOWER';
const phase=process.env.MOKREW_PDF_HISTORY_PHASE;
const rounds=200;

async function run({root,id,workspace,file,out}) {
  const directory=join(root,'state');
  const runtime=new RunningTree(directory);
  const owner=runtime.tree.startById('mokrew.documents');
  const current=()=>owner.store.read().documents.find(d=>d.id===id);
  const invoke=(name,args={})=>runtime.dispatch(name,{workspace,id,...args});
  const read=async i=>{
    const {document,content}=await readToolResult(runtime,workspace,'document_read',{id,pdf:{scope:'text',page:1,limit:3}});
    assert.equal(content.items[1].text,text(i));
    assert.equal(current().cursor,i);
    return {revision:document.revision,target:content.items[1].editTarget};
  };
  const snapshots=[];
  const record=step=>{
    const {history,cursor,pdfTransactions,recoveryBase}=current();
    const baseBytes=recoveryBase?statSync(join(owner.folder,recoveryBase)).size:0;
    const row={step,cursor,history:history.length,transactions:pdfTransactions?.length??0,baseBytes};
    snapshots.push(row);
    assert.equal(row.transactions,history.length);
  };
  try {
    if(!id) {
      workspace=(await runtime.dispatch('workspace.add',{path:join(root,'workspace')})).id;
      id=(await runtime.dispatch('document.open',{workspace,path:file})).id;
      await invoke('document.mode',{edit:true});
      let live=await read(0);
      const original=readFileSync(file);
      record('open');
      for(let i=1;i<=rounds;i++){
        await invoke('document.pdfEdit',{revision:live.revision,edit:{operation:'replaceText',pageNumber:1,target:live.target,text:text(i)}});
        live=await read(i);
        if(i%100===0) record('edit-'+i);
      }
      assert.equal(current().history.length,rounds);
      assert.equal(snapshots.at(-1).baseBytes,original.length);
      assert.deepEqual(readFileSync(file),original);
      for(let i=rounds;i>rounds-100;i--) await invoke('document.command',{direction:'undo'});
      await read(100);
      record('undo-100');
    } else {
      await read(100);
      record('recovered-mid-history');
      assert.equal(current().history.length,rounds);
      for(let i=100;i<rounds;i++) await invoke('document.command',{direction:'redo'});
      await read(rounds);
      record('redo-100');
      const status=await invoke('document.status');
      assert.ok(status.canUndo && !status.canRedo && status.dirty);
      await invoke('document.save');
      record('saved');
      assert.equal((await invoke('document.status')).dirty,false);
      copyFileSync(file,join(out,'reopened.pdf'));
    }
  } finally {await runtime.close()}
  process.stdout.write(JSON.stringify({id,workspace,pid:process.pid,snapshots})+'\n');
}

if(process.env.MOKREW_PDF_CHECKPOINT_TEST) await checkpoints(...JSON.parse(process.env.MOKREW_PDF_CHECKPOINT_TEST));
else if(phase) await run(JSON.parse(phase));
else test('PDF-K-216 200 native edits of one AST target, 100 undos, fresh runtime and 100 redos',()=>{
  const root=realpathSync(mkdtempSync(join(out,'history-')));
  const folder=join(root,'workspace');
  mkdirSync(folder);
  const file=join(folder,'history.pdf');
  const source=sample(fixture);
  writeFileSync(file,source);
  const child=data=>JSON.parse(execFileSync(process.execPath,['--expose-gc',fileURLToPath(import.meta.url)],
    {encoding:'utf8',timeout:150000,env:{...process.env,MOKREW_DEFAULT_WORKSPACE_DIR:join(root,'home'),
      MOKREW_PDF_HISTORY_PHASE:JSON.stringify({root,file,out,...data})}}).trim().split('\n').at(-1));
  try {
    const edits=child({});
    assert.deepEqual(readFileSync(file),source);
    const restored=child({id:edits.id,workspace:edits.workspace});
    assert.notEqual(edits.pid,restored.pid);
    execFileSync(verifier,['-c',
      'import sys,pymupdf;pdf=pymupdf.open(sys.argv[1]);assert not pdf.is_repaired and len(pdf)==3 and pdf[0].search_for(sys.argv[2]) and not pdf[0].search_for(sys.argv[3])',
      file,text(rounds),text(0)]);
    writeFileSync(join(out,'history.json'),JSON.stringify({fixture,edits,restored,output:sha(readFileSync(file))},null,2));
  } finally {rmSync(root,{recursive:true,force:true})}
});

async function checkpoints(source,out) {
  const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
  const {readPdfAgentAst:read}=await engine('document/pdfAgentAst');
  const s=open(source,sample(fixture));
  const weak=[],states=[];
  const facts=()=>({
    revision:s.ast().revision,
    compiled:sha(s.serialize()),
    pageIds:s.ast().pages.map(p=>p.meta.nodeId),
    nodes:Array.from(s.ast().objectNodes,([k,v])=>[k,v.meta.nodeId,v.meta.dirtyState]),
    text:read(s.ast(),{scope:'text',lastPage:s.ast().pages.length,limit:100}).items.map(i=>[i.page,i.text,i.astSelection?.nodeId]),
  });
  const record=()=>{states.push(facts());weak.push(new WeakRef(s.ast()))};
  const replace=i=>{
    const target=read(s.ast(),{scope:'text'}).items[1].editTarget;
    s.apply({operation:'replaceText',pageNumber:1,target,text:text(i)});
  };
  record();
  for(let i=1;i<=20;i++) {
    replace(i);
    record();
  }
  s.apply({operation:'appendText',pageNumber:1,text:'HISTORY 021',x:30,y:75});
  record();
  s.apply({operation:'movePage',pageNumber:1,position:3});
  record();
  s.apply({operation:'duplicatePage',pageNumber:3,position:1});
  record();
  const collect=async()=>{for(let i=0;i<3;i++){await new Promise(resolve=>setImmediate(resolve));global.gc()}};
  await collect();
  const collected=weak.flatMap((w,i)=>w.deref()===undefined?[i]:[]);
  assert.ok(collected.includes(3) && collected.includes(21) && collected.includes(22),'old AST indexes still retained '+collected);
  for(let i=states.length-2;i>=0;i--) {
    assert.equal(s.undo(),true);
    assert.deepEqual(facts(),states[i]);
  }
  assert.equal(s.undo(),false);
  await collect();
  for(let i=1;i<states.length;i++) {
    assert.equal(s.redo(),true);
    assert.deepEqual(facts(),states[i]);
  }
  assert.equal(s.redo(),false);
  const latest=s.ast().revision;
  for(let i=0;i<8;i++) s.undo();
  replace(999);
  assert.ok(s.ast().revision>latest);
  assert.equal(s.redo(),false);
  assert.equal(read(s.ast(),{scope:'text'}).items[1].text,text(999));
  const file=join(out,'branched.pdf');
  writeFileSync(file,s.serialize());
  writeFileSync(join(out,'checkpoints.json'),JSON.stringify({collected,steps:states.map(r=>[r.revision,r.compiled,r.pageIds]),branch:s.ast().revision},null,2));
  s.close();
}
if (!phase && !process.env.MOKREW_PDF_CHECKPOINT_TEST) test('PDF-K-216 GC and cold history preserve identity, bytes, creation, page movement, duplication and branch',()=>{
  sample(fixture);
  execFileSync(process.execPath,['--expose-gc',fileURLToPath(import.meta.url)],{timeout:60000,env:{...process.env,
    MOKREW_PDF_CHECKPOINT_TEST:JSON.stringify([fixture,out])}});
});
