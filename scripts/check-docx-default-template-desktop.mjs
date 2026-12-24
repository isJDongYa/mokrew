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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {book,q,sha} from './check-docx-story-paper-desktop.mjs';

export const fixtures=[book[0],'docx-41-identity.dotx'];
const variant='北湾试验模板.dotx',target='按默认模板建立.docx';
const caption='Package Custody Register';
const first='.document-body .office-page p[data-paragraph="word:para:E0000000"]';
const btn=(root,name)=>root+' button[aria-label='+q(name)+']';
const properties=word=>({
  title:word.blocks[0].text,style:word.blocks[0].styleId,layout:word.sections[0].pageLayout,
});
const menu='.word-file-menu';
const creation=menu+' .word-file-submenu:not([hidden])';
const defaultItem=btn(creation,'从默认模板新建');

export async function check(ctx) {
  const d=localDocxDriver(ctx);
  const {activeDocument,project,mouseClick,until,evaluate,shot,waitForFolder,passed}=ctx;
  const trace=[];
  const note=(step,details)=>{trace.push({step,...details});d.record('default-template',null,trace)};
  const source=name=>join(project,name);
  const input=name=>readFileSync(source(name));
  const original=fixtures.map(f=>sha(input(f)));
  const template=open(fixtures[1],input(fixtures[1]));
  const paragraph=template.read({scope:'body',limit:1}).word.items[0];
  template.apply({kind:'word.setSectionLayout',sectionId:template.ast().word.sections[0].id,
    pageWidth:595.3,pageHeight:841.9,margins:{left:69,right:54,bottom:66,top:58}});
  template.apply({kind:'word.setParagraphFormat',paragraphId:paragraph.id,paragraphFormat:{styleId:'Heading1'}});
  writeFileSync(source(variant),template.save(),{flag:'wx'});template.close();
  const rebuilt=open(variant,input(variant)),expected=properties(rebuilt.ast().word);
  rebuilt.close();
  assert.equal(expected.title,caption);assert.equal(expected.style,'Heading1');
  assert.deepEqual(expected.layout.margins,{top:58,bottom:66,left:69,right:54});
  const templateHash=sha(input(variant));
  note('template',{original,templateHash,expected});
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const visible=s=>evaluate('!!document.querySelector('+q(s)+')?.offsetWidth');
  const click=async s=>{await d.observe(s);await mouseClick(s);await idle()};
  const submenu=async enabled=>{
    await click('.document-ribbon:not([hidden]) .office-file-menu');
    await click(btn(menu,'新建…的更多选项'));
    await d.observe(defaultItem);
    assert.equal(await evaluate('document.querySelector('+q(defaultItem)+').disabled'),!enabled);
  };
  await ctx.resize(1670,1000);
  await d.scenario(fixtures[0]);
  const origin=await activeDocument(),before=properties(await d.word());
  const n=before.title.length;
  await d.clickGlyph(first,n);await d.select(first,first,n,n);await d.typing('原');
  await d.expect(first,before.title+'原');
  await d.roundtrip(w=>w.blocks[0].text===before.title,w=>w.blocks[0].text===before.title+'原');
  const prior=properties(await d.word()),cursor=(await d.status()).cursor;
  assert.notEqual(prior.style,expected.style);
  assert.notEqual(prior.layout.width,expected.layout.width);
  note('source edit',{origin,prior,cursor,undoRedo:true});
  const originIntact=async()=>{
    await until(async()=>await activeDocument()===origin&&await visible(first),'original tab remains');
    await d.expect(first,prior.title);
    const {dirty,cursor:position}=await d.status();
    assert.ok(dirty);assert.equal(position,cursor);assert.deepEqual(properties(await d.word()),prior);
    assert.deepEqual(fixtures.map(f=>sha(input(f))),original);assert.equal(sha(input(variant)),templateHash);
    note('source retained',{origin,dirty,position});
  };
  await submenu(false);await shot('f017-unset');
  await click(btn(creation,'本机上的模板…'));
  const checkbox=d.picker+' input[type=checkbox][aria-label="设为当前工作区的默认模板"]';
  await click(checkbox);await shot('f017-register');await d.pick(variant);
  const fresh=async phase=>{
    await until(async()=>!!await activeDocument()&&await activeDocument()!==origin&&await visible(first),'new template draft');
    await d.expect(first,caption);
    const {id,path}=await d.status(),result=properties(await d.word());
    assert.ok(!path);assert.deepEqual(result,expected);
    note(phase,{id,result});await shot('f017-'+phase);return id;
  };
  const close=()=>click('.tab[data-active=true] .tab-close');
  const initial=await fresh('register-draft');await close();await originIntact();
  await submenu(true);await shot('f017-from-default');await click(defaultItem);
  const created=await fresh('default-draft');assert.notEqual(created,initial);
  const end=caption.length,edited=caption+' Q';
  await d.clickGlyph(first,end);await d.select(first,first,end,end);await d.typing(' Q');await d.expect(first,edited);
  await d.roundtrip(w=>w.blocks[0].text===caption,w=>w.blocks[0].text===edited);
  await click('.document-ribbon:not([hidden]) .office-file-menu');await click(btn(menu,'保存'));
  await waitForFolder(project);
  const field=d.picker+' .path-picker-details input';
  await evaluate('document.querySelector('+q(field)+').select()');
  await d.typing(target);await click(d.picker+' .path-picker-accept:enabled');
  await until(async()=>(await d.status()).path===source(target),'saved below isolated workspace');
  const saved=sha(input(target));note('saved',{created,edited,saved,undoRedo:true});
  copyFileSync(source(target),join(ctx.savedChecklistSamples,target));
  copyFileSync(source(variant),join(ctx.savedChecklistSamples,variant));
  await close();await originIntact();
  await submenu(true);await click(btn(creation,'清除默认模板'));
  await submenu(false);await shot('f017-cleared');
  await d.press('Escape','Escape',27);await d.press('Escape','Escape',27);await idle();await originIntact();
  await ctx.host.runtime.dispatch('document.discard',{id:created});
  await ctx.toggleMax(false);await ctx.openOffice(target,'.office-page');
  await d.expect(first,edited);const after=properties(await d.word());
  assert.deepEqual(after,{...expected,title:edited});assert.notEqual(await activeDocument(),created);
  assert.equal(sha(input(variant)),templateHash);assert.equal(sha(input(target)),saved);
  assert.deepEqual(fixtures.map(f=>sha(input(f))),original);
  note('reopened',{after,id:await activeDocument(),saved,templateHash});
  await shot('f017-reopened');passed('UI-F017');
}
