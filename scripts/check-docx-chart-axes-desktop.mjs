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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {strFromU8,unzipSync} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {chartFixtures} from './check-docx-chart-desktop.mjs';
import {chartPart,book,sheet,missingPoint} from './docx-chart-axis-cases.mjs';
export {chartFixtures};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const drawing='.document-body .office-page [data-word-chart="11"]';
const panel='[role=tab][aria-label="图表设计"]';
const repair='button[aria-label="修复轴编号"]';
const edit='[role=group][aria-label="编辑数据"] button[aria-label="Measured"]';
const form='.form-popover form';
const input=form+' textarea[aria-label="数据值（每行一个）"]';
const ids=['-2068027336','-2113994440'];
export async function repairAxis(context){
  const {project,ui,evaluate,mouseClick,until,shot,resize,hit,valueOf,waitForForm,passed}=context;
  const name=chartFixtures[0],p=probe(context,name),d=localDocxDriver(context);
  const file=join(project,name),source=readFileSync(file);
  const report={name,source:hash(source),events:[]};
  p.prepare((xml,parts)=>{missingPoint(parts);return xml});
  const original=readFileSync(file);
  report.initial=hash(original);
  const record=(stage,data)=>{report.events.push({stage,...data});p.report('axis-paper',report)};
  const image='.document-body .office-page .word-chart > img';
  const select=async()=>{
    await d.observe(drawing);
    await evaluate(ui(drawing)+'.scrollIntoView({block:"center"})');
    await mouseClick(drawing+' img');await hit('show chart tools',panel);
  };
  const pixels=async()=>{
    await until(()=>evaluate('Boolean('+ui(image)+'?.complete&&'+ui(image)+'.naturalWidth>=640)'),'wait for chart pixels');
    return evaluate('('+function(){
      const img=document.querySelector('.document-body .office-page .word-chart > img');
      const canvas=document.createElement('canvas');canvas.width=640;canvas.height=320;
      const ctx=canvas.getContext('2d');ctx.drawImage(img,0,0,640,320);
      const pixels=ctx.getImageData(0,0,640,320).data;
      const columns=[];
      for(let x=60;x<610;x++){
        let count=0;
        for(let y=56;y<240;y++){
          const at=(640*y+x)*4;
          if(pixels[at]===66&&pixels[at+1]===121&&pixels[at+2]===181)count++;
        }
        if(count>16)columns.push(x);
      }
      return columns.filter((x,i)=>!i||columns[i-1]!==x-1);
    }.toString()+')()');
  };
  const wait=async n=>until(async()=>(await d.status()).cursor===n,'chart history at '+n);
  const check=async(stage,n)=>{
    const chart=(await d.word()).blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId==='11').image.chart;
    const series=chart.plots[0].series[0],axes=chart.axes.map(a=>a.id),bars=await pixels();
    record(stage,{n,axes,bars,points:series.valueIndexes,labels:series.categoryIndexes,values:series.values});
    assert.deepEqual(axes,n?ids.map(v=>String(Number(v)>>>0)):ids);
    assert.deepEqual(series.valueIndexes,[0,2]);assert.deepEqual(series.categoryIndexes,[0,2]);
    assert.deepEqual(series.values,n===2?[43,61]:[42,52]);
    assert.equal(bars.length,2);assert.ok(bars[1]-bars[0]>270,'the missing middle point must not shift the last bar');
  };
  const round=async n=>{
    await wait(n);await check('applied',n);
    await d.history('撤销');await wait(n-1);await check('undo',n-1);
    await d.history('重做');await wait(n);await check('redo',n);
  };
  await resize(1770,980);await d.scenario(name);await select();await check('source',0);
  await shot('chart-negative-axes');await mouseClick(repair);
  await round(1);await shot('chart-repaired-axes');
  if(!await evaluate('Boolean('+ui(edit)+'?.getClientRects().length)'))await select();
  assert.equal(await evaluate('Boolean('+ui(repair)+')'),false);
  await hit('edit sparse series',edit);await d.observe(input);
  assert.equal(await evaluate(ui(input)+'.value'),'42\n\n52');
  await shot('chart-sparse-grid');await valueOf(input,'43\n\n61');await mouseClick(form+' button[type=submit]');
  await waitForForm();await round(2);
  await p.reopen();await check('cold',2);
  await evaluate(ui(image)+'.scrollIntoView({block:"center"})');
  await shot('chart-repaired-reopened');
  const final=readFileSync(file),a=unzipSync(original),b=unzipSync(final);
  const changed=Object.keys(b).filter(k=>!a[k]||hash(a[k])!==hash(b[k])).sort();
  assert.deepEqual(changed,[chartPart,book]);
  const xml=strFromU8(unzipSync(b[book])[sheet]);
  assert.doesNotMatch(xml,/r="[AB]3"/u);
  assert.match(xml,/<c r="B4"[^>]*><v>61<\/v>/u);
  record('saved',{saved:hash(final),changed});
  passed('DR-05-Axes-Paper');
}
