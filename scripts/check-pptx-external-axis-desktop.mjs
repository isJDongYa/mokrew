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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { axisExpected, axisFile, axisPhase, inspectAxis, checkAxisParts } from './pptx-external-axis-handoff.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';

export async function checkAxisHandoff(ctx,getPath,saveAndReopen){
  const { openOffice, evaluate, ui, valueOf, shot, host, activeDocument, hit, until, mouseClick,
    waitForForm, resize, savedChecklistSamples, passed }=ctx;
  assert.ok(['A','B','C','verify'].includes(axisPhase));
  const original=readFileSync(getPath());
  await resize(1800,1050);
  await openOffice(axisFile,'.document-body .slide-surface[data-document-page="1"]:not([hidden])');
  const read=async selector=>(await host.runtime.dispatch('document.preview',
    {id:await activeDocument(),view:'pptx-agent-ast',selector})).content.pptx;
  const ready=async selector=>until(()=>evaluate('Boolean('+ui(selector)+')'),'visible '+selector);
  const chart='.document-body .slide-surface[data-document-page="2"]:not([hidden]) [data-slide-shape="6"]';
  const ribbon='.document-ribbon:not([hidden]) ';
  const form='.form-popover form ';
  const stages=[];
  const openTools=async ()=>{
    const mode='.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean('+ui(mode)+')'))await hit('enter edit mode',mode);
    await ready('.document-mode[aria-label="只读"]:not([aria-busy])');
    await hit('show page 2','.office-nav [data-slide-number="2"]');
    await ready(chart+' .office-chart');
    await mouseClick(chart);
    await hit('select chart tools',ribbon+'[data-office-tab="chart"]');
  };
  const bounds=async ()=>{
    const button=ribbon+'button[aria-label="主轴范围"]:not(:disabled)';
    await ready(button);
    await evaluate(`(()=>{
      const b=${ui(button)};
      if (!b.getClientRects().length) b.closest('[data-office-group="compact"]')?.querySelector('.office-group-trigger')?.click();
      b.click();
    })()`);
    await ready(form+'input[aria-label="最大值"]');
  };
  const field=label=>form+'input[aria-label="'+label+'"]';
  const inspect=async (name,changed)=>{
    const expected=axisExpected(changed);
    await until(async ()=>{
      const result=await read({scope:'chart',slideId:'257',shapeId:'6',seriesIndex:0,pointIndex:1});
      const value=result.chart.axes.find(x=>x.type==='value');
      return value.minimum===expected.lower && value.maximum===expected.upper &&
        value.majorUnit===expected.major && result.chart.pointSource.value===expected.value;
    },'chart state '+name);
    const state=await inspectAxis(read,changed);
    stages.push({name,state});
    return state;
  };
  await openTools();
  await inspect('before',false);
  const point=field('系列 1 · 数值 · 2');
  const showData=async()=>{
    await hit('open native series data',ribbon+'button[aria-label="编辑图表数据"]:not(:disabled)');
    await ready(point);
  };
  if(axisPhase!=='verify'){
    if(axisPhase==='B'){
      await showData();
      assert.equal(await evaluate(ui(point)+'.value'),'39');
      await valueOf(point,'41');
    }else{
      await bounds();
      if(axisPhase==='A'){
        await valueOf(field('最小值'),'10');
        await valueOf(field('最大值'),'80');
      }else{
        await valueOf(field('主要单位'),'14');
      }
    }
    await hit('apply chart changes',form+'button[type=submit]');
    await waitForForm();
    await inspect('live',true);
    for (const [name,changed] of [['撤销',false],['重做',true]]) {
      await hit(name,'.office-quick-actions button[aria-label="'+name+'"]:not(:disabled)');
      await inspect(name,changed);
    }
    await saveAndReopen({sha256:sha256(original)});
    await openTools();
  }
  const state=await inspect('reopened',true);
  await bounds();
  for(const [label,value] of [['最小值',10],['最大值',80],['主要单位',axisExpected(true).major]]){
    assert.equal(await evaluate(ui(field(label))+'.value'),String(value));
  }
  await shot('p080-'+axisPhase+'-bounds');
  for(const type of ['keyDown','keyUp'])await ctx.call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await waitForForm();
  await showData();
  assert.equal(await evaluate(ui(point)+'.value'),String(state.source.value));
  await shot('p080-'+axisPhase+'-data');
  await hit('close data editor',form+'button[aria-label="取消"]');
  await waitForForm();
  const final=readFileSync(getPath());
  const parts=checkAxisParts(original,final,state);
  if(process.env.MOKREW_PPTX_EXTERNAL_SOURCE)assert.deepEqual(readFileSync(process.env.MOKREW_PPTX_EXTERNAL_SOURCE),original);
  if(savedChecklistSamples){
    copyFileSync(getPath(),join(savedChecklistSamples,'handoff.pptx'));
    writeFileSync(join(savedChecklistSamples,'handoff.json'),JSON.stringify({input:sha256(original),output:sha256(final),
      stages,parts,axisPhase,saveAs:process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS==='1'},null,2)+'\n');
  }
  passed('PPTX External P080 embedded workbooks, data table and value axis bounds');
}
