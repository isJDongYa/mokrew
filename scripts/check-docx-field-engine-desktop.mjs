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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';
import {installFields,statisticsRows,advanceRows} from './docx-field-engine-cases.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

const name='docx-59-interactive-field-register.docx';
export const cases=[name];
const paper='.document-body .office-page[data-document-page]';
const tab=caption=>'.document-ribbon:not([hidden]) [role=tab][aria-label="'+caption+'"]';
async function start(c,tag,rows){
  const input=assertTestCopy(c.project,name),copy=join(c.project,name),part='word/document.xml';
  const src=unzipSync(readFileSync(copy));
  src[part]=strToU8(installFields(rows,strFromU8(src[part]),src));
  writeFileSync(copy,zipSync(src));
  const prepared=input.check(),logs=[];
  const d=localDocxDriver(c);
  await c.resize(1570,960);await d.scenario(name);
  const paint=()=>c.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async selector=>{await d.observe(selector);await c.mouseClick(selector);await paint()};
  const record=async (label,data={})=>{
    const {cursor,dirty}=await d.status(),{fields,revisions}=await d.word();
    logs.push({label,cursor,dirty,source:input.hash,prepared,copy:input.check(),
      revisions:revisions.map(({id,text,type})=>[id,text,type]),
      fields:fields.map(f=>[f.instruction,f.result,!!f.locked]),...data});
    d.record(tag,null,logs);
  };
  await record('open');
  const original=await d.status();
  const commit=async (verify)=>{
    await verify();await record('refresh');
    for(const [direction,step] of [['撤销',0],['重做',1]]){
      await d.history(direction);
      await c.until(async()=> (await d.status()).cursor===original.cursor+step,direction+' history');
      await paint();await record(direction);
      if(step)await verify();
      else assert.deepEqual(logs.at(-1).fields,logs[0].fields);
    }
    await c.saveDocument();
    await c.reopenSavedOffice(name,paper);
    await verify();await record('reopen');d.record(tag,name,logs);
    await c.shot(tag+'-reopen');
  };
  return {...d,record,paint,click,commit};
}

export async function qtCount(c){
  const d=await start(c,'wf-statistics',statisticsRows('complex'));
  const result=async()=> (await d.word()).fields.map(f=>f.result);
  const expected=['4','777','8','777',''];
  assert.deepEqual(await result(),['0','777','0','777','Index marker']);
  await d.click(tab('审阅'));
  for(const [caption,mode] of [['最终稿','final'],['原稿','original'],['显示标记的原始状态','original-markup'],['标记视图','markup']]){
    const button=await c.evaluate("[...document.querySelectorAll('button[aria-label=\"修订显示\"]')].find(b=>!b.disabled&&b.getClientRects().length)?.closest('.document-reading-controls')?'.document-reading-controls':'.document-ribbon'");
    await d.click(button+' button[aria-label="修订显示"]');
    await d.click('[role=menuitem][aria-label="'+caption+'"]');
    await d.observe('.document-body[data-word-review-mode="'+mode+'"]');
    await d.click('.document-ribbon button[aria-label="字数统计"]');
    await d.observe('[data-word-count-scope=document]');
    const counts=await c.evaluate('["words","characters"].map(key=>Number(document.querySelector("[data-word-count="+key+"]").textContent))');
    await d.record(mode,{counts});
    assert.deepEqual(counts,[4,8]);
    await c.shot('wf-statistics-'+mode);
    await d.press('Escape','Escape',27);
    await d.paint();
  }
  await d.click(tab('引用'));await d.command('更新所有正文域');
  await c.until(async()=> (await result())[0]==='4','explicit field refresh');
  await d.commit(async()=>assert.deepEqual(await result(),expected));
  c.passed('WF-041','WF-043');
}

export async function qtAdvance(c){
  const d=await start(c,'wf-advance',advanceRows('complex'));
  const measure=async()=>{
    const coords=await c.evaluate('('+function(){
      const rows=[...document.querySelectorAll('.document-body .office-page p[data-paragraph]')];
      const box=(row,value)=>[...rows[row].children].find(item=>item.textContent===value).getClientRects()[0];
      const first=box(0,'origin'),moved=box(0,'offset'),back=box(0,'returned'),baseline=box(1,'origin'),next=box(1,'baseline');
      return {x:moved.left-first.right,y:moved.top-first.top,resetX:back.left-first.left,
        resetY:(back.top-first.top)-(next.top-baseline.top),firstLine:next.top-baseline.top};
    }+')()');
    await d.record('measure',{coords});
    assert.ok(coords.firstLine>10&&Math.abs(coords.x-8*4/3)<1.25&&Math.abs(coords.y+4)<1.25
     &&Math.abs(coords.resetX)<1&&Math.abs(coords.resetY)<1,JSON.stringify(coords));
  };
  await measure();await c.shot('wf-advance-before');
  await d.click(tab('引用'));await d.command('更新所有正文域');
  await c.until(async()=> (await d.word()).fields.at(-1).result==='5','neighbor formula updated');
  await d.commit(async()=>{
    await measure();
    assert.deepEqual((await d.word()).fields.map(f=>f.result),['OLD','HELD','UNCHANGED','5']);
  });
  c.passed('WF-002');
}
