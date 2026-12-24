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
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {book,setup,statusCount} from './check-docx-status-reading-desktop.mjs';
import {changes} from './check-docx-menu-views-desktop.mjs';
import {reviewProofing,checkReviewLanguage,checkReviewSpelling} from './check-docx-review-ribbon-desktop.mjs';
import {comparisonPair as pair,checkDocxComparisonReport} from './check-docx-review-edits-desktop.mjs';
export {book,changes,reviewProofing,pair};

const para=p=>'.document-body .office-page p[data-paragraph="'+p.id+'"]';
async function titleSelection(c,key,command){
  const t=await setup(c,book[0],key),{d}=t;
  const first=await t.focus(),p=para(first);
  assert.equal(await d.select(p,p,2,5),'观测站');
  await t.idle();
  if(key==='nativeToolChinese'){
    await command('设置拼写检查语言…');
    const field='.form-popover form input[aria-label="语言标签"]';
    await d.observe(field);
    const language=await t.property(field,'value');
    const expected=first.runs[0].language||t.word.defaultLanguage?.language;
    t.log('Chinese title',{language,expected});
    assert.equal(language,expected);await t.shot('language');
    await d.press('Escape','Escape',27);await t.idle();await t.finish();return;
  }
  await command('中文简繁转换…');
  const root='dialog.word-settings[open]';
  await d.observe(root);
  const field=name=>t.property(root+' [name='+name+']','value');
  const form={action:await field('action'),scope:await field('scope'),unit:await field('unit')};
  const hint=await t.property(root,'innerText');
  t.log('conversion settings',{form,hint});
  assert.match(hint,/异体字/u);
  assert.deepEqual(form,{action:'traditional',scope:'selection',unit:'word'});
  const state=w=>{
    const first=w.blocks[0];
    return {text:first.text,style:first.styleId,runs:first.runs.flatMap(r=>Array.from(r.text,
      ()=>[r.bold,r.italic,r.fontSize,r.fontFamily,r.language,r.color])),others:w.blocks.slice(1).map(b=>b.text)};
  };
  await t.shot('settings');
  const result=await t.step('convert',()=>t.click(root+' button[type=submit]:enabled'),state);
  assert.deepEqual(state(result),{...state(t.word),text:'北湾觀測站运行手册'});
  await t.shot('converted');await t.cold('saved',state);
}

async function track(c,key,command,rows){
  const t=await setup(c,changes[0],key),{d}=t;
  const first=await t.focus(),p=para(first);
  const synced=async checked=>{
    await t.to('review');
    const native=()=>rows('工具').find(row=>row.route.at(-1)==='修订');
    const button='.document-ribbon:not([hidden]) button[aria-label="修订"]';
    const entry=await c.until(()=>native()?.checked===checked&&native(),'track changes in native menu');
    const active=await t.property(button,'ariaPressed');
    t.log('review controls',{entry,active});assert.equal(active,String(checked));
    await t.shot('review-'+(await d.status()).cursor+'-'+checked);
  };
  const state=w=>({active:!!w.trackChanges,marks:w.revisions.map(({id,type,text,paragraphId})=>
    [id,type,text,paragraphId]),comments:(w.comments??[]).map(({id,text})=>[id,text])});
  const initial=state(t.word);
  assert.ok(!initial.active&&initial.marks.length);
  await synced(false);
  const change=()=>command('修订');
  const started=state(await t.step('enable',change,state));
  assert.deepEqual(started,{...initial,active:true});await synced(true);
  assert.equal(await d.select(p,p,0,1),'R');
  const typed=state(await t.step('replace',()=>d.typing('X'),state));
  assert.deepEqual(typed.comments,initial.comments);
  assert.equal(typed.marks.length,initial.marks.length+2);
  assert.deepEqual(typed.marks.filter(r=>r[3]!==first.id),initial.marks);
  assert.deepEqual(typed.marks.filter(r=>r[3]===first.id).map(r=>r[2]).sort(),['R','X']);
  const stopped=state(await t.step('disable',change,state));
  assert.deepEqual(stopped,{...typed,active:false});
  await synced(false);await t.cold('reviewed',state);
}
export async function checkNativeTool(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const id={Words:'100',Track:'101',Convert:'099',Chinese:'098-zh',Spell:'097',Language:'098-run',Compare:'102'}[key.slice('nativeTool'.length)];
  assert.ok(id);
  await runNativeMenu(c,key,async(press,rows)=>{
    const nativeTool=label=>press('工具',label);
    const context={...c,nativeTool,passed:()=>{}};
    if(key==='nativeToolWords')return statusCount(context,()=>nativeTool('字数统计…'));
    if(key==='nativeToolTrack')return track(context,key,nativeTool,rows);
    if(key==='nativeToolCompare')return checkDocxComparisonReport(context);
    if(key==='nativeToolLanguage')return checkReviewLanguage(context);
    if(key==='nativeToolSpell')return checkReviewSpelling(context);
    return titleSelection(context,key,nativeTool);
  });
  c.passed('UI-N'+id);
}
