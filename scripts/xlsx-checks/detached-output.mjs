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
import { documentCheck, installed, tree as installationRoot } from '../document-check.mjs';
import { fixtureFiles } from '../document-service-fixture.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import * as fs from 'node:fs';
import {join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'detached-output');
const { start } = await installed('growth.documents/dist/compatibility/index.js');
const { Documents } = await installed('growth.documents/dist/documents.js');
const { Store,atomicWrite,atomicWriteNew } = await installed('storage/dist/index.js');
const { create } = await installed('growth.document.xlsx/dist/format.js');

const out=checkFiles.output;
const samples=checkFiles.fixtures;
const hash=body=>createHash('sha256').update(body).digest('hex');
const read=fs.readFileSync;
const sha=path=>hash(read(path));
const build=sha(resolve(installationRoot, 'tree-lock.json'));
const first='workbook:sheet:1';
const set=value=>({kind:'sheet.setCell',sheet:first,cell:'B5',value});
const readCell=(session,cell)=>session.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:first,cell}}).xlsx.cell.value;

async function fixture(t,tag,name,make=x=>x){
  const root=join(out,tag);
  const path=join(root,'source',name),target=join(root,'moved','folder','new.xlsx');
  fs.mkdirSync(join(root,'source'),{recursive:true});
  fs.mkdirSync(join(root,'moved','folder'),{recursive:true});
  const parent=join(samples,name),body=make(read(parent));
  fs.writeFileSync(path,body,{flag:'wx'});
  const report={build,name,original:sha(parent),source:sha(path),steps:[]};
  const store=new Store(join(root,'session')),provider=create(),reviews=start();
  const context={callId:'project',session:{id:'reader',workspaceId:'book',turns:[]},signal:new AbortController().signal};
  const documents=new Documents(store,{},{
    path:(_,file)=>{if(file!==path&&file!==target)throw new Error('Outside authorization');return file},
    plan:(_context,_retry,execute)=>({execute}),
  },fixtureFiles({...fs,atomicWrite,atomicWriteNew}),{},()=>provider,()=>context,
    undefined,undefined,undefined,undefined,undefined,undefined,undefined,undefined,()=>reviews);
  t.after(async()=>{await documents.close();store.close();await provider.release();fs.rmSync(join(root,'session'),{recursive:true,force:true})});
  const {id}=await documents.open({path},context);await documents.mode(id,true);
  const edit=async command=>documents.command(id,{revision:documents.get(id).revision,command});
  const step=(phase,state={})=>report.steps.push({phase,...state});
  const finish=()=>{
    assert.equal(sha(parent),report.original);assert.equal(sha(path),report.source);
    fs.writeFileSync(join(root,'proof.json'),JSON.stringify(report,null,2));
  };
  return {documents,id,path,target,provider,context,step,edit,finish};
}

const part='xl/externalLinks/_rels/upstream.xml.rels';
const external='../../supplies/Source%20data.xlsx';
const local='../notes/Archive%20entry.pdf#page=2';
const destination=(base,link)=>fileURLToPath(new URL(link,pathToFileURL(base)));
test('Resolve workbook links on a detached revision before changing the open file identity',async t=>{
  const {documents,id,path,target,provider,context,step,edit,finish}=await fixture(t,'relocation','xlsx-94-offline-formulas.xlsx',body=>{
    const z=unzipSync(body);
    z[part]=strToU8(strFromU8(z[part]).replace('file:///fixture/absent/North%20Station%20Readings.xlsx',external));
    return zipSync(z,{level:5,mtime:new Date(2026,0,1)});
  });
  const state=()=>{const {path,revision,version,cleanCursor,history,dirty}=documents.get(id);
    return {path,revision,version,cleanCursor,history:history.length,dirty}};
  const initial=state();
  await edit(set(24));
  await edit({kind:'sheet.setHyperlink',sheetId:first,range:'B5',target:local,tooltip:'Notes'});
  await edit({kind:'sheet.setHyperlink',sheetId:first,range:'C5',target:'https://example.invalid/book'});
  const before=state(),root=provider.get(id).native.ast();
  const original=root.workbook.externalReferences.find(q=>q.pathRelationshipId==='rNorthBook');
  assert.equal(original.externalTarget,external);
  const links=s=>s.worksheets.get(first).hyperlinks;
  assert.equal(links(root).find(q=>q.reference==='B5').target,local);
  step('dirty',{initial,before,external,local});
  fs.writeFileSync(target,'reserved',{flag:'wx'});
  await assert.rejects(documents.save(id,target,context),/已存在/u);
  assert.deepEqual(state(),before);assert.equal(provider.get(id).native.ast(),root);
  assert.equal(read(target,'utf8'),'reserved');
  step('refused',state());fs.unlinkSync(target);
  const saved=await documents.save(id,target,context);
  assert.equal(saved.path,target);assert.equal(saved.dirty,false);assert.equal(saved.version,sha(target));
  step('published',{path:target,output:saved.version});
  const confirm=session=>{
    const ast=session.ast();
    const ref=ast.workbook.externalReferences.find(q=>q.pathRelationshipId==='rNorthBook').externalTarget;
    const link=links(ast).find(q=>q.reference==='B5');
    assert.notEqual(ref,external);assert.equal(destination(path,external),destination(target,ref));
    assert.notEqual(link.target,local);assert.equal(destination(path,local),destination(target,link.target));
    assert.equal(new URL(link.target,pathToFileURL(target)).hash,'#page=2');
    assert.equal(link.tooltip,'Notes');
    assert.equal(links(ast).find(q=>q.reference==='C5').target,'https://example.invalid/book');
    assert.equal(readCell(session,'B5'),24);
    return {ref,link:link.target,targets:[destination(target,ref),destination(target,link.target)]};
  };
  await documents.preview(id,{view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:first,cell:'B5'}});
  const live=confirm(provider.get(id).native);
  step('rebound',live);
  const history=direction=>documents.command(id,{direction,revision:documents.get(id).revision});
  await history('undo');
  await history('undo');
  assert.ok(!links(provider.get(id).native.ast()).find(q=>q.reference==='B5'));
  assert.equal(provider.get(id).native.ast().workbook.externalReferences.find(q=>q.pathRelationshipId==='rNorthBook').externalTarget,live.ref);
  await history('redo');
  await history('redo');
  assert.deepEqual(confirm(provider.get(id).native),live);
  step('undo-redo',state());
  await documents.discard(id);
  const disk=open(target,read(target),{preview:false});
  try{
    assert.deepEqual(confirm(disk),live);
    disk.apply(set(26));assert.equal(readCell(disk,'B5'),26);assert.ok(disk.undo());assert.ok(disk.redo());
    step('cold',live);
  }finally{disk.close()}
  finish();
});

for(const outcome of ['current','stale','abort'])test('An accepted save review retains its provider on last-view close: '+outcome,async t=>{
  const {documents,id,path,target,provider,step,edit,finish}=await fixture(t,outcome,'arch07-X417-73b932fb.xlsx');
  const view='document-compatibility';
  const command=n=>({kind:'sheet.setCell',sheet:first,cell:'A1',value:n});
  await edit(command(11));
  const revision=documents.get(id).revision;
  const request={view,revision,review:{stage:'save'}};
  const {content}=await documents.preview(id,request);
  assert.equal(content.results.length,2);
  assert.equal(content.origin.revision,revision);
  const acquired=Promise.withResolvers(),release=Promise.withResolvers();
  const project=provider.project.bind(provider),close=provider.close.bind(provider);
  let closed=false,afterClose=0;
  provider.close=key=>{if(key===id){closed=true;step('released')}return close(key)};
  provider.project=async (key,request,signal)=>{
    const result=await project(key,request,signal);
    if(request.view===view){
      step('accepted',{revision});acquired.resolve();
      await release.promise;
      if(closed)afterClose++;
    }
    return result;
  };
  const token=new AbortController();
  const pending=documents.preview(id,request,token.signal);
  await Promise.race([acquired.promise,pending.then(()=>assert.fail('review was not held'))]);
  if(outcome!=='current'){
    await edit(command(19));
    assert.equal(readCell(provider.get(id).native,'A1'),19);
    step('later-edit',{value:19});
  }
  const closing=documents.discard(id);
  await new Promise(resolve=>setImmediate(resolve));
  assert.equal(closed,false);
  if(outcome==='abort')token.abort();
  release.resolve();
  if(outcome==='current'){
    const result=await pending;
    assert.deepEqual(result.content,content);
    step('current',{origin:result.content.origin});
  }else{
    await assert.rejects(pending,outcome==='abort'?{name:'AbortError'}:{code:'DOCUMENT_STALE_RESULT'});
    step(outcome);
  }
  assert.equal(fs.existsSync(target),false);
  await closing;
  assert.equal(afterClose,0);assert.equal(closed,true);
  assert.throws(()=>provider.get(id));assert.throws(()=>documents.get(id));
  step('closed',{afterClose,unchanged:sha(path)});
  finish();
});
