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
import {open} from './check-docx-story-paper-desktop.mjs';
import {pair,flow} from './docx-list-paste-fixture.mjs';
export const fixtures=[pair[0]];
export const listFlow=c=>inspect(c,false);
export const listSectionReset=c=>inspect(c,true);
const id=i=>'word:para:7A09000'+i;
const row=n=>'p[data-paragraph="'+id(n)+'"]';
const labels=['Readout OLD next OLD','Readout 7 next 9.','Readout 6 next 8.','Readout 12 next 14.'];
async function inspect(c,reset){
  const key=reset?'list-break':'list-flow';
  const t=await open(c,fixtures[0],key,(xml,parts)=>flow(xml,parts,reset));
  const {test,d,log,idle,edit,round,save}=t;
  const original=reset?6:7;
  const cache=reset?2:1;
  const papers=t.word.blocks.filter(p=>p.listMarker?.kind==='picture');
  assert.equal(papers.length,2);
  assert.equal(t.word.sections.length,2);
  const active=t.word.blocks.findIndex(p=>p.id===id(1));
  const prior=t.word.blocks.slice(active-3,active);
  assert.equal(prior[0].listMarker.text,'6.');
  assert.equal(prior[1].text,'');assert.equal(prior[2].type,'table');
  const rendered=async(scope)=>{
    const snapshot=await c.evaluate('('+((scope,ids)=>{
      const rows=[...document.querySelectorAll(scope+' p[data-paragraph]')];
      const node=id=>rows.find(p=>p.dataset.paragraph===id);
      const serial=rows.filter(p=>p.querySelector('.word-list-marker')).map(p=>{
        const tag=p.querySelector('.word-list-marker'),picture=tag.querySelector('img');
        return [p.dataset.paragraph,tag.dataset.listMarker,picture?.naturalWidth];
      });
      return {serial,fields:node(ids[2])?.textContent,list:ids.slice(0,2).map(id=>node(id)?.querySelector('.word-list-marker')?.dataset.listMarker)};
    })+')('+JSON.stringify(scope)+','+JSON.stringify([id(1),id(2),id(3)])+')');
    return snapshot;
  };
  const state=async(stage,value,at)=>{
    const [a,b,fields]=await Promise.all([1,2,3].map(n=>test.read({scope:'paragraph',id:id(n),explainFormat:true})));
    const outline=(await test.read({scope:'outline'})).items.find(p=>p.id===id(1));
    const list=[value+'.',value+1+'.'];
    assert.deepEqual([a.listMarker.text,b.listMarker.text],list);
    assert.equal(outline.listMarker.text,list[0]);
    assert.equal(outline.listMarker.chapterNumber,String(value));
    assert.equal(fields.text,labels[at]);
    assert.equal((await test.read({scope:'paragraph',id:prior[0].id})).listMarker.text,'6.');
    const visible=await c.until(async()=>{
      const paper=await rendered('.document-body .office-page');
      return paper.fields===labels[at]&&paper.list.join('/')===list.join('/')&&paper;
    },'list and fields '+stage);
    await idle();log(stage,{list,outline,values:fields.text,source:a.format.numbering,visible});return visible;
  };
  const apply=async(label,command,pre,post)=>{
    await edit(()=>test.edit(command));await state(label,...post);
    await c.shot(key+'-'+label);
    await round(stage=>state(label+' '+stage,...(stage==='undo'?pre:post)));
  };
  await c.evaluate('document.querySelector('+JSON.stringify(row(1))+').scrollIntoView({block:"center"})');
  await state('input',original,0);
  await apply('refresh',{kind:'word.refreshFields'},[original,0],[original,cache]);
  await apply('restart',{kind:'word.editList',action:'restart',startParagraphId:id(1),start:12},[original,cache],[12,cache]);
  await apply('refresh-again',{kind:'word.refreshFields'},[12,cache],[12,3]);
  await d.clickGlyph(row(2),2);await edit(()=>d.typing('T'));
  const line=async()=>await test.read({scope:'paragraph',id:id(2)});
  const savedLine=(await line()).text;
  assert.ok(savedLine.startsWith('ReTcord'));
  await round(async stage=>assert.equal((await line()).text,stage==='undo'?t.word.blocks[active+1].text:savedLine));
  await save();assert.equal((await line()).text,savedLine);
  const reopened=await state('cold',12,3);
  await t.click('.document-reading-controls:not([hidden]) button[aria-label="打印预览"]');
  const print=await c.until(async()=>{
    const sheet=await rendered('.word-print-sheets .word-print-paper');
    return sheet.serial.filter(([, ,width])=>width===24).length===2 && sheet;
  },'both authored picture markers printed at native resolution');
  assert.deepEqual(print,reopened);log('print',print);
  await c.shot(key+'-print');c.passed(reset?'ED-14-reset':'ED-14-continue');
}
