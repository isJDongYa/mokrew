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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8} from 'fflate';
import {controlDriver} from './check-docx-oc-controls-desktop.mjs';
import {book,action} from './check-docx-story-paper-desktop.mjs';
import {addLinks,checkRemoval,facts,form,id,main,release} from './docx-control-links-fixture.mjs';
export {book};
export const files=[form],existing=[form,release];
const query=s=>'document.querySelector('+JSON.stringify(s)+')';
const page='.document-body .office-page ';
const node=n=>page+'[data-word-control-id="'+id(n)+'"]';
const popup='.form-popover form';
const target=(word,n)=>word.contentControls.find(x=>x.id===String(n));
const box=async(c,t,n)=>{
  const s=node(n);
  await t.show(s);
  if(await c.evaluate(query(s)+'.hasAttribute("data-word-text-control")'))await t.d.clickGlyph(s,1);
  else await t.click(s);
  await t.idle();
};
const change=async(c,t,label,values)=>{
  await t.press('控件属性');await t.d.observe(popup);await t.fill(values);await t.shot(label);
  return t.step(label,()=>t.click(popup+' button[type=submit]:enabled'),facts);
};
function prepare(_xml,parts){return strFromU8(addLinks(parts)[main])}
async function begin(c,label){
  const t=await controlDriver(c,form,label,prepare);
  assert.equal(target(t.word,700).webExtension.state,'created');
  assert.equal(target(t.word,701).webExtension.state,'linked');
  assert.equal(target(t.word,702).webExtension.state,'unbound');
  return t;
}
async function remove(c,t,n){
  const initial=readFileSync(join(c.project,form));
  const labels=await t.step('remove-'+n,()=>t.press('移除内容控件'),facts);
  assert.equal(target(labels,n),undefined);
  const {w}=await t.cold('remove-'+n,facts);
  assert.equal(target(w,n),undefined);
  const path=join(c.project,form);
  copyFileSync(path,join(c.savedChecklistSamples,'controls-'+n+'.docx'));
  t.log('retained',checkRemoval(initial,readFileSync(path),n));
}
export async function checkCreated(c) {
  const t=await begin(c,'control-created');
  await box(c,t,700);await t.to();await t.shot('selected');
  await remove(c,t,700);c.passed('MX-012');
}
export async function checkLinked(c) {
  const t=await begin(c,'control-linked');
  await box(c,t,701);await t.d.press('Escape','Escape',27);await t.to();await t.shot('selected');
  await remove(c,t,701);c.passed('MX-013');
}
export async function checkControlProperties(c){
  const t=await begin(c,'control-properties');
  await t.focus();await t.to();
  assert.ok(await c.evaluate(query(action('控件属性'))+'.disabled'));
  await t.shot('unavailable');await box(c,t,700);
  await t.press('控件属性');await t.d.observe(popup);
  const value=key=>t.read(popup+' [aria-label="'+key+'"]','value');
  assert.equal(await value('标题'),'站点编号');assert.equal(await value('标记'),'fixture-700');
  assert.equal(await value('删除控件'),'false');assert.equal(await value('编辑内容'),'false');
  await t.fill({'标题':'Cancel','删除控件':'true'});await t.shot('cancel');
  await t.d.press('Escape','Escape',27);await t.idle();
  assert.equal((await t.d.status()).cursor,0);assert.deepEqual(facts(await t.d.word()),facts(t.word));
  await box(c,t,700);
  const locked=await change(c,t,'properties',{'标题':'Station','标记':'R-302','删除控件':'true','编辑内容':'false'});
  const current=target(locked,700);assert.equal(current.lock,'control');assert.equal(current.title,'Station');assert.equal(current.tag,'R-302');
  await box(c,t,700);await t.to();assert.ok(await c.evaluate(query(action('移除内容控件'))+'.disabled'));
  const edit=await t.step('edit-under-lock',()=>t.d.typing('9'),facts);
  assert.equal(target(edit,700).text,'N9B-012');
  await box(c,t,700);
  const sealed=await change(c,t,'seal',{'删除控件':'false','编辑内容':'true'});
  assert.equal(target(sealed,700).lock,'content');
  await box(c,t,700);await t.to();
  assert.equal(await t.read(node(700),'contentEditable'),'false');
  assert.equal(await c.evaluate(query(action('移除内容控件'))+'.disabled'),false);
  await t.shot('sealed');
  await t.cold('properties',facts);
  c.passed('UI-D008');
}

const item=name=>'[role=menuitem][aria-label="'+name+'"]';
async function grouping(c,t,label,availability,expectedText){
  await t.press('控件组合');await t.d.observe(item('取消组合'));
  const menu=await c.evaluate('Array.from(document.querySelectorAll("[role=menuitem]"),n=>[n.ariaLabel,!n.disabled&&n.ariaDisabled!=="true"])');
  t.log(label,{menu});await t.shot(label);
  assert.deepEqual(menu,[['组合',availability[0]],['取消组合',availability[1]]]);
  if(expectedText!==undefined){
    const snapshot=await t.d.status();
    await t.d.press('Escape','Escape',27);await t.idle();
    assert.equal((await t.d.status()).cursor,snapshot.cursor);
    assert.equal(await c.evaluate('getSelection().toString()'),expectedText);
  }
}
export async function checkNoGroup(c){
  const t=await controlDriver(c,book[0],'controls-empty');
  assert.equal(t.word.contentControls?.length||0,0);
  await t.focus();await t.to();await grouping(c,t,'empty',[false,false],'');
  c.passed('UI-D010','UI-D012');
}
async function combine(c,again){
  const t=await controlDriver(c,form,again?'controls-ungroup':'controls-group');
  const a=target(t.word,700),b=target(t.word,701),z=target(t.word,702);
  await t.focus();await t.to();await grouping(c,t,'no-control',[false,false],'');
  const para=p=>page+'p[data-paragraph="'+p.paragraphId+'"]';
  const ends=await c.evaluate(`(()=>{
    const head=${query(para(a))}.firstElementChild.getBoundingClientRect(),end=${query(node(701))}.getBoundingClientRect();
    return [{x:head.left+.2,y:head.top+head.height/2},{x:end.right+9,y:end.top+end.height/2}];
  })()`);
  for(const [index,type] of ['mousePressed','mouseMoved','mouseReleased'].entries())
    await c.call('Input.dispatchMouseEvent',{type,...ends[index?1:0],buttons:index===2?0:1,button:'left',clickCount:1});
  await t.idle();
  const selected=await c.evaluate('getSelection().toString()');
  t.log('range',{selected,first:a.text,second:b.text,ends});
  assert.ok(selected.includes(a.text)&&selected.includes(b.text)&&selected.includes('复核日期'));
  await grouping(c,t,'selected',[true,false],selected);
  await grouping(c,t,'apply',[true,false]);
  const grouped=await t.step('group',()=>t.click(item('组合')),facts);
  const owner=grouped.contentControls.find(v=>v.type==='group');
  assert.ok(owner);assert.equal(target(grouped,700).parentContentControlId,owner.contentControlId);
  assert.equal(target(grouped,701).parentContentControlId,owner.contentControlId);assert.deepEqual(target(grouped,702),z);
  await t.shot('grouped');
  for(const p of [a,b]){
    assert.equal(await t.read(para(p),'contentEditable'),'false');
    assert.equal(await t.read(para(p),'dataset.wordGroupId'),owner.contentControlId);
  }
  assert.equal(await t.read(para(z),'dataset.wordGroupId'),undefined);
  await box(c,t,700);await t.to();assert.ok(await c.evaluate(query(action('移除内容控件'))+'.disabled'));
  const entered=await t.step('inside',()=>t.d.typing('4'),facts);
  assert.equal(target(entered,700).text,'N4B-012');assert.equal(target(entered,701).text,b.text);
  await t.shot('inside');
  if(again){
    await box(c,t,700);await grouping(c,t,'return',[false,true]);
    const ungrouped=await t.step('ungroup',()=>t.click(item('取消组合')),facts);
    const expected=facts(t.word);expected[0].text='N4B-012';
    assert.deepEqual(facts(ungrouped),expected);
    await t.cold('removed',facts);
  }else{
    const {w}=await t.cold('kept',facts);
    assert.equal(target(w,700).parentContentControlId,owner.contentControlId);
    assert.equal(target(w,701).parentContentControlId,owner.contentControlId);
  }
}
export async function checkGroup(c){
  await combine(c,false);c.passed('UI-D010','UI-D011');
}
export async function checkUngroup(c){
  await combine(c,true);
  await c.toggleMax(false);
  const t=await controlDriver(c,release,'controls-existing');
  const before=target(t.word,3908);
  assert.equal(before.parentContentControlId,id(3907));assert.equal(before.lock,'both');
  await box(c,t,3908);await grouping(c,t,'existing',[false,true]);
  const changed=await t.step('ungroup-existing',()=>t.click(item('取消组合')),facts);
  assert.equal(target(changed,3908).parentContentControlId,undefined);
  assert.equal(target(changed,3908).lock,'both');assert.equal(target(changed,3908).text,before.text);
  await t.cold('existing',facts);c.passed('UI-D012');
}

import {withFormattingLock,controlRuns} from './docx-control-links-fixture.mjs';
export const lockFiles=[release];
export async function formatControl(c){
  const t=await controlDriver(c,release,'control-format',(xml)=>withFormattingLock(xml));
  const s=node(3906);
  const read=w=>({text:target(w,3906).text,allowed:target(w,3906).formattingAllowed,
    lock:target(w,3906).lock,runs:controlRuns(w,3906)});
  const before=read(t.word);assert.equal(before.lock,'both');assert.equal(before.allowed,true);
  await t.show(s);assert.equal(await t.read(s,'ariaReadOnly'),'true');
  await t.d.clickGlyph(s,2);
  await t.d.typing('Y');await t.idle();
  assert.equal((await t.d.status()).cursor,0);assert.deepEqual(read(await t.d.word()),before);
  await t.shot('input-denied');
  assert.equal(await t.d.select(s,s,0,4),'Keep');
  await t.shot('selected');
  const after=read(await t.step('italic',()=>t.press('斜体','home'),read));
  assert.equal(after.text,before.text);
  assert.deepEqual(after.runs[0].slice(0,3),['Keep',true,true]);
  assert.deepEqual(after.runs[1].slice(0,3),[' lock closed',true,false]);
  assert.deepEqual(after.runs[2],before.runs[1]);
  await t.shot('changed');
  await t.cold('format',read);
  const painted=await c.evaluate('Array.from('+query(s)+'.querySelectorAll(".word-run"),r=>[r.textContent,getComputedStyle(r).fontStyle])');
  assert.deepEqual(painted[0],['Keep','italic']);
  c.passed('MX-052');
}
