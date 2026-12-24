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
import {unzipSync} from 'fflate';
import {pointCase} from './docx-chart-point-cases.mjs';
import {chartPart,book} from './docx-chart-axis-cases.mjs';
export const files=['docx-45-pressure-trends-during-drawdown.docx'];

const cases={
  pointCell:['OX-017','bar','c15','normal','数据点','categoryFilterExceptions'],
  pointPie:['OX-025','pie','c15','pie-series','系列','series'],
  pointGuid:['OX-071','bar','c16','normal','数据点','categoryFilterExceptions'],
  pointBubble:['OX-070','bubble','c16','normal','三维气泡','bubble3D'],
  pointMap:['OX-072','bar','c16','normal','数据点标识 · S1 #3','datapointuniqueidmap'],
  pointLabel:['OX-073','bar','c16','normal','数据标签','dLbl'],
  pointExplode:['OX-074','pie','c16','normal','扇区分离','explosion'],
  pointNegative:['OX-075','bar','c16','normal','负值反色','invertIfNegative'],
  pointMarker:['OX-076','line','c16','normal','标记','marker'],
  pointFill:['OX-078','bar','c16','normal','填充和线条','spPr'],
  pointDisplay:['OX-101','bar','c16','codes','缺失值显示','dataDisplayOptions16'],
  pointLevel:['OX-079','bar','c16','levels','多级分类标签','multiLvlStrLit'],
  pointNumeric:['OX-112','bar','c16','codes','数字格式 · 数值缓存','formatcode2','element'],
  pointAxis:['OX-113','bar','c16','codes','数字格式 · 坐标轴','formatcode2','attribute'],
};
export async function checkChartPoints(c){
  const scenario=process.env.MOKREW_DOCX_SCENARIO;
  const [id,kind,version,mode,prefix,key,format]=cases[scenario];
  const file=join(c.project,files[0]),restore=['series','categoryFilterExceptions'].includes(key);
  const input=pointCase(readFileSync(file),kind,version,mode);
  writeFileSync(file,input);
  const dispatch=async method=>c.host.runtime.dispatch('document.'+method,{id:await c.activeDocument()});
  const drawing='.office-page [data-word-chart="11"]',image=drawing+' img';
  const trace=[];
  const inspect=async stage=>{
    const word=(await dispatch('preview')).content.word;
    const graph=word.blocks.find(b=>b.drawingId==='11').chart;
    const summarize=s=>[s.index,s.order,s.name,s.valueFormula,s.values,s.categoryFormula,s.categories,s.xValues,s.yValues];
    const plot=graph.plots[0],result={series:plot.series.map(summarize),hidden:(plot.filteredSeries??[]).map(summarize),
      ext:(graph.extensions??[]).map(({name,key,index,value,cell,format})=>({name,key,index,value,cell,format}))};
    await c.until(()=>c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify('.office-page .word-chart img')+')).some(n=>n.complete&&n.naturalWidth>100&&n.getBoundingClientRect().height>20)'),'visible chart image');
    trace.push({stage,result});await c.shot(scenario+'-'+stage);return result;
  };
  const edit='button.document-mode[aria-label="编辑"]',paper='.document-body .office-page';
  const action=name=>'.document-ribbon button[aria-label="'+name+'"]:not(:disabled)';
  await c.resize(1810,1000);await c.openOffice(files[0],paper);
  await c.hit('edit chart from file tree',edit);
  await c.until(()=>c.evaluate('Boolean('+c.ui(image)+')'),'bound chart');
  await c.evaluate(c.ui(image)+'.scrollIntoView({block:"center",behavior:"instant"})');
  const start=await inspect('before');
  await c.mouseClick(image);await c.hit('edit chart options','[role=tab][aria-label="图表设计"]');
  await c.hit('open scoped chart options',action(restore?'恢复筛选数据':'重置图表项目'));
  const options='.form-popover select';
  await c.until(()=>c.evaluate('Boolean('+c.ui(options)+')'),'point menu');
  const choices=await c.evaluate('Array.from('+c.ui(options)+'.options,o=>[o.value,o.label])');
  const chosen=choices.filter(([,s])=>s.startsWith(prefix));assert.equal(chosen.length,1,JSON.stringify(choices));
  trace.push({stage:'options',choices,chosen});await c.valueOf(options,chosen[0][0]);await c.shot(scenario+'-form');
  const cursor=(await dispatch('status')).cursor;
  const wait=async pos=>c.until(async()=>(await dispatch('status')).cursor===pos,'chart history '+pos);
  await c.click('.form-popover button[type=submit]');await c.waitForForm();await wait(cursor+1);
  const after=await inspect('after');
  if(key==='series'){
    assert.equal(start.hidden.length,1);assert.deepEqual(after.series,[start.hidden[0],start.series[0]]);assert.deepEqual(after.hidden,[]);
  }else if(restore){
    assert.deepEqual(start.series[0][4],[42,52]);assert.deepEqual(after.series[0][4],[42,39,52]);
    assert.deepEqual(after.series[0][6],['Batch 31','Batch 32','Batch 33']);assert.deepEqual(start.series[1],after.series[1]);
    assert.equal(after.ext.filter(f=>f.name===key).length,0);
  }else{
    const target=f=>f.name===key&&(!format||f.format===format)&&(key!=='datapointuniqueidmap'||f.index===2);
    assert.equal(start.ext.filter(target).length,1);assert.deepEqual(after.ext,start.ext.filter(f=>!target(f)));
    if(key==='multiLvlStrLit') {
      const expected=structuredClone(start.series);assert.deepEqual(expected[0][6],['Batch 31 / North','Batch 33 / South']);
      expected[0][6]=['Batch 31','Batch 33'];assert.deepEqual(after.series,expected);
    }else assert.deepEqual(after.series,start.series);
  }
  for(const [name,pos,expected] of [['撤销',cursor,start],['重做',cursor+1,after]]){
    await c.hit('chart history '+name,'.office-quick-actions button[aria-label="'+name+'"]:not(:disabled)');
    await wait(pos);assert.deepEqual(await inspect(pos===cursor?'undo':'redo'),expected);
  }
  await c.saveDocument();
  const stored=readFileSync(file),parts=unzipSync(stored),before=unzipSync(input);
  assert.notDeepEqual(parts[chartPart],before[chartPart]);assert.deepEqual(parts[book],before[book]);
  const output=c.savedChecklistSamples;
  writeFileSync(join(output,scenario+'.docx'),stored);
  await c.reopenSavedOffice(files[0],paper);
  assert.deepEqual(await inspect('cold'),after);
  writeFileSync(join(output,scenario+'.json'),JSON.stringify(trace,null,2));c.passed(id);
}
