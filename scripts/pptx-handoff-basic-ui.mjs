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
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';

const notes='.office-slide-notes-page[open] textarea.office-slide-notes-page-text';
const show='.office-slideshow[open]';
const valueField=(s,p)=>'系列 '+(s+1)+' · 数值 · '+(p+1);
async function chartEditor(c,driver,chart){
  const {go,canvas,visible,tool,tab,field}=driver;
  await go(chart.slideId);
  const node=canvas+' [data-slide-shape="'+chart.id+'"]';
  await visible(node+' .office-chart');await c.mouseClick(node);
  await tab('图表工具');await tool('编辑图表数据');
  const input=(s,p)=>field+' input[aria-label="'+valueField(s,p)+'"]';
  await visible(input(0,0));
  return input;
}

export async function editBasic(c,code,i,target,driver){
  const {go,tab,tool,click,canvas,visible,field,key}=driver;
  const {ui,evaluate,call,until,mouseClick}=c;
  if(code==='P050'){
    await go('258');
    if(!i){await tab('放映');return tool('取消隐藏幻灯片')}
    if(i===1){
      await tab('视图');await tool('备注页');await visible(notes);
      const before=await evaluate(ui(notes)+'.value');
      assert.ok(target.notes[2].startsWith(before+' '));
      await mouseClick(notes);await evaluate(ui(notes)+'.setSelectionRange('+before.length+','+before.length+')');
      await call('Input.insertText',{text:target.notes[2].slice(before.length)});
      return click('.office-slide-notes-page[open] button[aria-label="应用备注"]');
    }
    await tab('开始');
    const shape=canvas+' [data-slide-shape="2"]';
    await mouseClick(shape+' [data-slide-text-offset="0"]');
    const editor=shape+' [data-slide-inline-editor]';
    if(!await evaluate('Boolean('+ui(editor)+')'))await key('F2',113);
    await visible(editor);
    const before='Hidden verification slide';
    await evaluate(selectSlideText(ui(editor),0,before.length));
    assert.equal(await evaluate('getSelection().toString()'),before);
    await call('Input.insertText',{text:target.titles[2]});return commitSlideText(c);
  }
  if(i===1){
    const input=await chartEditor(c,driver,target.charts[0]),p=code==='P046'?1:0;
    const selected=ui(input(0,p));
    assert.equal(await evaluate(selected+'.value'),p?'38':'42');
    await evaluate(selected+'.focus();'+selected+'.select()');
    await call('Input.insertText',{text:String(target.charts[0].series[0].values[p])});
    await evaluate(ui(field)+'.requestSubmit()');return c.waitForForm();
  }
  const table=target.tables[0];
  await go(table.slideId);await tab('开始');
  const cell=canvas+' td[data-slide-cell="'+table.cellId+'"]';
  const glyph=cell+' [data-slide-text-offset="0"]';
  await visible(glyph);await mouseClick(glyph);
  const editor=cell+'[data-slide-inline-editor]';
  await until(()=>evaluate('document.activeElement==='+ui(editor)),'table cell editor active');
  await evaluate(selectSlideText(ui(editor),0,2));
  const next=table.grid[1][1];
  assert.equal(await evaluate('getSelection().toString()'),i?next:'42');
  if(i)await tool('加粗');
  else await call('Input.insertText',{text:next});
  await mouseClick(canvas+' td[data-slide-cell="'+table.id+':cell:0:0"]');
}

export async function verifyBasic(c,code,target,driver){
  const {go,tab,tool,choose,visible,click,key}=driver;
  const {ui,evaluate,until}=c;
  const edit='.document-mode[aria-label="编辑"]';
  if(await evaluate('Boolean('+ui(edit)+')'))await click(edit);
  await visible('.document-mode[aria-label="只读"]');
  if(code!=='P050'){
    const values=[];
    for(const chart of target.charts){
      const input=await chartEditor(c,driver,chart);
      const displayed=[];
      for(const [s,series] of chart.series.entries()){
        const row=[];
        for(const [p,expected] of series.values.entries()){
          const field=input(s,p);await visible(field);
          const actual=await evaluate(ui(field)+'.value');assert.equal(actual,String(expected));
          row.push(actual);
        }
        displayed.push(row);
      }
      values.push(displayed);
      await click(driver.field+' button[aria-label="取消"]');await c.waitForForm();
    }
    return {values};
  }
  await go('258');await tab('视图');await tool('备注页');await visible(notes);
  const value=await evaluate(ui(notes)+'.value');assert.equal(value,target.notes[2]);
  await key('Escape',27);await until(()=>evaluate('!'+ui(notes)),'notes dismissed');
  const plans=[];
  for(const [name,expected] of [['',target.shown],target.shows[0]]){
    await tab('放映');
    if(name){await tool('放映指定方案');await choose(name)}else await tool('从头放映');
    const seen=[];
    const stage=show+' .office-slideshow-stage',picker=show+' select[aria-label="跳转幻灯片"]';
    for(const id of expected){
      if(seen.length)await click(show+' button[aria-label="下一页"]');
      await until(()=>evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(id)),'show '+id);
      const list=await evaluate('Array.from('+ui(picker)+'.options).map(o=>Number(o.text.split(" · ")[0]))');
      assert.deepEqual(list,expected.map(id=>target.order.indexOf(id)+1));
      assert.doesNotMatch(await evaluate(ui(stage)+'.textContent'),/Speaker note [1-5] \/|full text retained\./u);
      seen.push(id);
    }
    plans.push(seen);await click(show+' button[aria-label="关闭"]');
  }
  return {plans,note:value};
}
