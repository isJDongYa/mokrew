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
import { fixtureEngine } from './document-service-fixture.mjs';
import assert from 'node:assert/strict';
import {chmodSync,copyFileSync,readFileSync,statSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

export async function checkRecoveredWord({app,project,workspace,call,status,file,sha,write,out}){
  const before=file();
  await call('mode',{edit:true});
  await call('command',{revision:(await status()).revision,command:{kind:'word.insertParagraph',text:'New draft after replacement'}});
  const draft=await status();
  const mode=statSync(project).mode & 0o777;
  let denied;
  try {
    chmodSync(project,0o555);
    await assert.rejects(call('save',{revision:draft.revision}),err=>{
      denied={code:err.code,reason:err.message};
      return /权限|禁止|EPERM|EACCES|写入/u.test(err.message);
    });
    assert.deepEqual(file(),before);
    assert.deepEqual(await status(),draft);
    assert.equal(draft.dirty,true);
    write('revoked',{before,denied,draft,after:await status(),file:file()});
  }finally{chmodSync(project,mode)}
  const alternate=join(project,'after-grant.docx');
  const after=await call('save',{revision:draft.revision,path:alternate});
  assert.equal(after.version,sha(alternate));
  assert.deepEqual(file(),before);
  copyFileSync(alternate,join(out,'after-grant.docx'));
  const name='docx-51-heading-contents.docx';
  const original=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','docx',name);
  const path=join(project,name);
  copyFileSync(original,path);
  const open=()=>app.dispatch('document.open',{workspace,path});
  let {id}=await open();
  const run=(key,args={})=>app.dispatch('document.'+key,{workspace,id,...args});
  const first=await run('mode',{edit:true});
  const consumer='mokrew.documents';
  const engine='mokrew.document.docx';
  const owner=app.tree.startById(consumer);
  const old=owner.formatEngine('docx');
  const prev=app.tree.startById(engine).get(id).native;
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const load=(pkg,file)=>import(pathToFileURL(join(tree,'node_modules','@mokrew',pkg,'dist',file+'.js')));
  const {documentEngine}=await load('contracts','document-engine');
  const {start,release}=await load('growth.document.docx','index');
  const {prepareDocxCommand}=await load('growth.document.docx','engine/docxRuntime/editor/commands');
  const {editDocxParts}=await load('growth.document.docx','engine/docxRuntime/editor/transaction');
  const {readOoxmlArchive}=await load('document','opc/opc/package');
  const contract=documentEngine('docx');
  const installed=await fixtureEngine('docx');
  const ast=prev.ast();
  const group=ast.word.contentsTables[0];
  const paragraphs={};
  let page=1;
  for(const block of ast.word.blocks)if(block.type==='paragraph'){
    paragraphs[block.id]={label:String(page),section:1,sectionPages:3,physical:page};
    if(block.runs.some(r=>r.break?.kind==='page'))page++;
  }
  assert.equal(page,3);
  const command={kind:'word.updateHeadingContents',tableId:group.id,scope:'all',pagination:{count:page,paragraphs}};
  const derived=prepareDocxCommand(ast,command).writeCommand;
  assert.equal(derived.kind,'word.writeHeadingContents');
  const plan=prev.plan(command);
  assert.equal(derived.rows.length,4);
  const candidate='fixture.docx.toc';
  let current;
  app.tree.register({child:installed.child, declaration:{...installed.declaration,id:candidate,provides:[contract]},
    start(wiring){current=start(wiring,{store:app.store});return current},release});
  const prior=await run('status');
  await app.tree.replace(consumer,contract,candidate);
  const view=await run('preview');
  const rebound=await run('status');
  assert.equal(rebound.revision,prior.revision);
  assert.notEqual(rebound.binding,prior.binding);
  const next=current.get(id).native;
  assert.notEqual(next.ast(),ast);
  const refusals=[];
  const refuse=async(key,action,pattern)=>{
    await assert.rejects(async()=>action(),err=>{
      refusals.push({key,code:err.code,message:err.message});
      return pattern.test(err.message);
    });
  };
  await refuse('old-provider',()=>old.apply(id,command),/失效|关闭/u);
  await refuse('old-binding',()=>run('command',{command,binding:prior.binding,revision:prior.revision}),/绑定|失效/u);
  await refuse('old-preview',()=>plan.confirm(),/closed|关闭|失效|active/u);
  await refuse('derived-plan',()=>editDocxParts(next.ast(),readOoxmlArchive(next.serialize()),derived),/plan is stale|失效/u);
  assert.deepEqual(await run('status'),rebound);
  assert.equal(sha(path),sha(original));
  await run('command',{command,revision:rebound.revision,binding:rebound.binding});
  const text=()=>next.ast().word.blocks.map(b=>b.text).filter(Boolean).join('\n');
  assert.ok(!text().includes('Tide board instructions (old)'));
  for (const direction of ['undo','redo']){
    await run('command',{revision:(await run('status')).revision,direction});
    assert.equal(text().includes('Tide board instructions (old)'),direction==='undo');
  }
  const saved=await run('save',{revision:(await run('status')).revision});
  assert.equal(saved.version,sha(path));
  await run('discard');
  id=(await open()).id;
  await run('preview');
  const word=current.get(id).native.ast().word;
  const rows=word.contentsTables[0].paragraphIds.map(id=>word.blocks.find(p=>p.id===id)?.text).filter(t=>t?.trim());
  assert.deepEqual(rows,derived.rows.map(r=>r.text+'\t'+r.page));
  copyFileSync(path,join(out,'updated.docx'));
  write('rebind',{build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),name,original:sha(original),
    first,prior,rebound,refusals,saved,output:sha(path),rows,layoutRevision:view.document?.revision});
}
