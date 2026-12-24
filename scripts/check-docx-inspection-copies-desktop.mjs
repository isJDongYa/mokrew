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
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setup } from './check-docx-region-transfer-desktop.mjs';
import { name, inspectionInput, verifyCopy } from './docx-inspection-copies.mjs';
import { sha } from './docx-edition-inputs.mjs';

export const files=[name];
const sheet='.word-inspection-dialog[open]',picker='.path-picker[open]';
const body='.document-body .office-page[data-document-page]';
const command=name=>'.document-ribbon:not([hidden]) button[aria-label="'+name+'"]:enabled';

export async function copies(c){
  const {project,mouseClick,evaluate,ui,shot,until}=c;
  const src=join(project,name),source=readFileSync(src);
  const d=await setup(c,name,'inspection-copies',bytes=>inspectionInput(bytes));
  const input=sha(readFileSync(src)),id=await c.activeDocument();
  const state=await d.status();
  await d.clickGlyph(body+' p[data-paragraph="word:para:44000001"]',3);
  const added='待交接';
  await d.typing(added);
  await d.count(1);
  const edited=await d.word();
  assert.ok(edited.blocks.some(b=>b.text?.includes(added)));
  const stamp=await d.status();
  assert.ok(stamp.dirty);
  assert.notEqual(stamp.revision,state.revision);
  const read=(s,attr='innerText')=>evaluate(ui(s)+'?.'+attr);
  const call=(action,args)=>c.host.runtime.dispatch(action,{workspace:c.workspace.id,...args});
  const results={input,revision:stamp.revision,copies:[]};
  const unchanged=async()=>{
    assert.equal(await c.activeDocument(),id);
    assert.ok(await evaluate('!!'+ui('.tab[data-document-id='+JSON.stringify(id)+']')));
    assert.equal(sha(readFileSync(src)),input);
    const current=await d.status();
    assert.equal(current.revision,stamp.revision);
    assert.equal(current.cursor,stamp.cursor);
    assert.equal(current.dirty,true);
    const word=await d.word();
    assert.deepEqual(word.comments,edited.comments);
    assert.deepEqual(word.revisions,edited.revisions);
    assert.deepEqual(word.people,edited.people);
    assert.ok(word.blocks.some(b=>b.text?.includes(added)));
  };
  const rejected=join(project,'not-published.docx');
  const copy={id,path:rejected,revision:stamp.revision,copy:'word-inspection',mode:'clean',confirm:true};
  for(const [patch,reason] of [[{revision:state.revision},/已变更/u],[{confirm:false},/检查范围/u],[{path:src},/新路径/u]]){
    await assert.rejects(call('document.save',{...copy,...patch}),reason);
    assert.ok(!existsSync(rejected));
    await unchanged();
  }
  const blocked=join(project,'unsupported-external.docx');
  writeFileSync(blocked,inspectionInput(source,true),{flag:'wx'});
  const peer=await call('document.open',{path:blocked});
  try{
    await assert.rejects(call('document.save',{...copy,id:peer.id,revision:peer.revision}),/未生成副本/u);
    assert.ok(!existsSync(rejected));
    results.incompleteBlocked=true;
  }finally{await call('document.discard',{id:peer.id})}
  await unchanged();
  await mouseClick('[role="tab"][aria-label="审阅"]');
  await mouseClick(command('修订显示'));
  await mouseClick('[role=menuitem][aria-label="最终稿"]');
  await until(()=>evaluate(ui('.document-body')+'?.dataset.wordReviewMode==="final"'),'Final display selected');
  assert.doesNotMatch(await read('.document-body'),/Private inspection queue|HIDDEN-ACCESS-931/u);
  await shot('inspection-final');
  await mouseClick('.office-file-menu');
  await mouseClick('[role=menuitem][aria-label="检查文档"]');
  await d.observe(sheet+' .word-inspection-scope');
  const report=await read(sheet);
  for(const value of ['1 条批注','6 项修订','审阅者 2 人','隐藏文字 1 处','外部关系 1 个','引用域 1 个',
    'docProps/core.xml','docProps/custom.xml','Private inspection queue','Inez Ramos','Nora Lew'])assert.ok(report.includes(value),value);
  results.scope=await read(sheet+' .word-inspection-scope');
  await shot('inspection-source');
  const begin=async(mode,leaf)=>{
    const button=sheet+' button[data-word-inspection-copy="'+mode+'"]';
    await evaluate(ui(button)+'.scrollIntoView({block:"center"})');
    await mouseClick(button);
    await c.waitForFolder(project);
    assert.equal(await read(picker+' .path-picker-details input','value'),leaf);
    assert.match(await read(picker+' .path-picker-notice'),mode==='clean'?/接受修订/u:/仅替换审阅者/u);
  };
  for(const mode of ['reviewers','clean']){
    const clean=mode==='clean',leaf=name.replace(/\.docx$/u,clean?'-清理.docx':'-审阅匿名.docx');
    const path=join(project,leaf);
    await begin(mode,leaf);
    await shot('inspection-'+mode+'-confirm');
    await mouseClick(picker+' .path-picker-action:not(.path-picker-accept):enabled');
    await until(()=>evaluate('!'+ui(picker)),'Cancel without publishing');
    assert.ok(!existsSync(path));
    await unchanged();
    await begin(mode,leaf);
    await mouseClick(picker+' .path-picker-accept:enabled');
    await until(async()=>!await evaluate('!!'+ui(picker))&&(await read(sheet+' .word-inspection-receipt'))?.includes(path),'Copy written and source still selected');
    await unchanged();
    await shot('inspection-'+mode+'-receipt');
    const saved=readFileSync(path),proof=await verifyCopy(saved,clean);
    const savedDoc=await call('document.open',{path});
    try{
      const {word}=(await call('document.preview',{id:savedDoc.id})).content;
      assert.equal(word.comments.length,proof.comments);
      assert.equal(word.revisions.length,proof.revisions);
      assert.ok(word.blocks.some(b=>b.text?.includes(added)));
    }finally{await call('document.discard',{id:savedDoc.id})}
    await assert.rejects(call('document.save',{...copy,path,mode}),/EEXIST/u);
    assert.equal(sha(readFileSync(path)),proof.sha256);
    results.copies.push({mode,leaf,...proof});
    d.record('inspection-copies',leaf,results);
    await unchanged();
  }
  await mouseClick(sheet+' button[aria-label="关闭"]');
  await until(()=>evaluate('!'+ui(sheet)),'Close the inspection');
  await unchanged();
  await d.back('撤销',0);
  assert.equal(sha(readFileSync(src)),input);
  assert.ok(!(await d.word()).blocks.some(b=>b.text?.includes(added)));
  await d.back('重做',1);
  assert.ok((await d.word()).blocks.some(b=>b.text?.includes(added)));
  await d.back('撤销',0);
  for(const proof of results.copies){
    await c.toggleMax(false);
    await d.scenario(proof.leaf);
    const cold=await d.word();
    assert.equal(cold.comments.length,proof.comments);
    assert.equal(cold.revisions.length,proof.revisions);
    assert.ok(cold.blocks.some(b=>b.text?.includes(added)));
    assert.equal(sha(readFileSync(join(project,proof.leaf))),proof.sha256);
    assert.equal(sha(readFileSync(src)),input);
    proof.reopened=true;
    await shot('inspection-'+proof.mode+'-reopened');
  }
  d.record('inspection-copies',name,results);
  c.passed('SV-13');
}
