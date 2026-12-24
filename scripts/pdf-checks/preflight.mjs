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
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const fault=Symbol.for('mokrew.test.pdf.stage.invalid');
const hooks=registerHooks({load(url,context,next){
  const result=next(url,context);
  if (!url.endsWith('/growth.document.pdf/dist/engine/pdfRuntime/editing/pdfDocumentEditor.js')) return result;
  const source=Buffer.from(result.source).toString();
  const needle='const mutation = buildMutation(after.model, [prepared]);';
  assert.equal(source.split(needle).length,2);
  return {...result,source:source.replace(needle,needle.replace('const','let')+
    'mutation = globalThis[Symbol.for("mokrew.test.pdf.stage.invalid")]?.(mutation, after) ?? mutation;')};
}});
after(()=>{delete globalThis[fault];hooks.deregister()});
const {setup,save,sha,out}=await import('./support/runtime.mjs');
const filename='pdf-50-canal-native-links-bookmarks-and-text.pdf';

test('PDF-K-035/036/038/045/046/225 same candidate for the Agent and the editor, cancel, fault and reject stale confirmation',()=>setup(async({runtime,open,tool,send,query})=>{
  const {id,path}=await open(filename);
  const active=()=>query(id,'text');
  const status=()=>send('document.status',{id});
  const before=await active();
  const initial=await status();
  const bytes=readFileSync(path);
  const target=before.items[1].editTarget;
  const command={operation:'replaceText',target,pageNumber:1,text:'UPPER BLUE TIDE LOWER'};
  const request={id,revision:initial.revision,edit:command};
  const preview={...request,view:'pdf-edit-plan',page:1};
  const candidate=await send('document.preview',preview);
  const plan=await tool('document_edit',{...request,previewOnly:true,previewPage:1});
  const {candidateRevision:firstVersion,...firstPlan}=JSON.parse(JSON.stringify(candidate.content));
  const {candidateRevision:nextVersion,...nextPlan}=plan.content;
  assert.notEqual(firstVersion,nextVersion);
  assert.deepEqual(firstPlan,nextPlan);
  const {image,...summary}=plan.content;
  assert.equal(summary.canCompile,true);
  assert.equal(summary.changed,true);
  assert.equal(summary.baseRevision,before.revision);
  assert.deepEqual(summary.output.objects,[target.streamObjectNumber+' '+target.streamGenerationNumber]);
  assert.deepEqual(summary.affectedPages.map(p=>p.after),[1]);
  assert.ok(summary.changes.some(c=>c.nodeId===target.nodeId));
  const png=Buffer.from(image,'base64');
  assert.equal(png.toString('hex',0,8),'89504e470d0a1a0a');
  writeFileSync(join(out,'candidate.png'),png);
  const owner=runtime.tree.startById('mokrew.documents');
  const stop=new AbortController();
  const pending=owner.preview(id,preview,stop.signal);
  stop.abort();
  await assert.rejects(pending,{name:'AbortError'});
  const verify=async()=>{
    assert.deepEqual(await active(),before);
    assert.deepEqual(await status(),initial);
    assert.deepEqual(readFileSync(path),bytes);
  };
  await verify();
  const invalid={...request,edit:{operation:'batch',edits:[command,{operation:'deletePage',pageNumber:765}]}};
  await assert.rejects(tool('document_edit',{...invalid,previewOnly:true}),/第 2 项/);
  await verify();
  let injected=0;
  globalThis[fault]=(mutation,ast)=>{
    injected++;
    const page=ast.model.getPages()[0];
    const resources={kind:'dict',entries:{...page.resources.entries,Font:{kind:'ref',objectNumber:888888,generationNumber:0}}};
    return {...mutation,objects:[...(mutation.objects??[]),{ref:page.pageRef,
      value:{kind:'dict',entries:{...page.dict.entries,Resources:resources}}}]};
  };
  try {
    await assert.rejects(send('document.pdfEdit',request),/未解析|引用/);
    await assert.rejects(tool('document_edit',request),/未解析|引用/);
    await assert.rejects(send('document.preview',preview),/未解析|引用/);
    assert.equal(injected,3);
  } finally { delete globalThis[fault]; }
  await verify();
  const accepted=await send('document.pdfEdit',request);
  assert.deepEqual(accepted.pdfChange.affectedPages,summary.affectedPages);
  assert.deepEqual(accepted.pdfChange.changedNodeIds,summary.changes.map(c=>c.nodeId));
  await assert.rejects(tool('document_edit',request),/revision|版本/);
  await assert.rejects(send('document.preview',preview),/版本/);
  assert.equal((await active()).items[1].text,command.text);
  await send('document.command',{id,direction:'undo'});
  assert.equal((await active()).items[1].text,before.items[1].text);
  await send('document.command',{id,direction:'redo'});
  await send('document.save',{id});
  const rechecked=await tool('document_read',{path,pdf:{scope:'text'}});
  assert.equal(rechecked.content.items[1].text,command.text);
  writeFileSync(join(out,'witness.pdf'),readFileSync(path));
  save('preflight',{filename,sha:sha(bytes),summary,injected,png:sha(png),published:accepted.pdfChange,saved:sha(readFileSync(path))});
}));
