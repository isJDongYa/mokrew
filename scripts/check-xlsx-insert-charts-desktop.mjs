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
import {unzipSync,strFromU8} from 'fflate';
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {homeFixtures};
const tab='.document-ribbon [data-office-tab=insert]';
const source=async t=>(await t.preview('workbench')).workbook.sheets;
const fields=caption=>'.form-popover [aria-label="'+caption+'"]';
const panel='.sheet-chart-options';
const gallery='.sheet-chart-gallery';
const visiblePixels=async(t,selector)=>{
  const data=await t.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+'),n=>{const p=n.getContext("2d").getImageData(0,0,n.width,n.height).data;const colours=new Set(new Uint32Array(p.buffer));return [n.width,n.height,colours.size,n.getBoundingClientRect().width]})');
  assert.ok(data.length&&data.every(([w,h,colours,display])=>w>60&&h>40&&colours>4&&display>10),JSON.stringify(data));
  return data;
};
export async function checkChartGalleries(ctx) {
  const t=await homeTools(ctx,'chart-galleries');
  const {select,click,wait,tool,shot,prove,evaluate,ui,value,roundtrip}=t;
  const charts=async()=>((await source(t))[0].drawings??[]).filter(d=>d.chart);
  const count=async()=>(await charts()).length;
  const open=async(ref,label)=>{await select(ref);await click(tab);await click(tool(label))};
  const groups=[
    ['柱形图','bar',3,'stacked','B3:C8','H4'],
    ['折线图','line',6,'standardMarker','B3:C8','O4'],
    ['饼图','pie',5,'ring','B3:C8','H17'],
    ['散点图','scatter',5,'lineMarker','I31:J33','O17'],
  ];
  const picks=[];
  for(const [i,[label,type,amount,variant,range,position]] of groups.entries()){
    if(type==='scatter'){
      for(const [ref,v] of [['I31',1],['J31',9],['I32',2],['J32',13],['I33',3],['J33',8]]){
        await select(ref);await ctx.pressEnter(t.bar,String(v));
        await t.until(async()=>String((await t.read({rowStart:31,rowCount:3}))[ref]?.value)===String(v),'numeric data '+ref);await t.painted();
      }
    }
    await open(range,label+'图库');
    await wait(gallery+' canvas');
    const names=await evaluate('Array.from(document.querySelectorAll(".sheet-chart-gallery button"),b=>[b.dataset.variant,b.ariaLabel])');
    assert.equal(names.length,amount);
    const tiles=await visiblePixels(t,gallery+' canvas');
    await shot('xlsx-gallery-'+type);
    await click(gallery+' [data-variant='+variant+']');
    await t.frame();
    console.log('Dialog',type,await evaluate(ui(panel)+'?.textContent.slice(-135)'),await value(t.field));
    if(!await t.shown(panel+' canvas'))await shot('xlsx-chart-wait-'+type);
    await wait(panel+' canvas');
    assert.equal(await value(fields('图表类型')),type);
    assert.equal(await value(fields('子类型')),variant);
    await click(fields('图表位置'));await t.type(position);
    const target=panel+' .primary-button';
    console.log('Chart ready',label,variant,await t.text(panel+' small'),await evaluate(ui(target)+'.disabled'));
    await click(target);
    await roundtrip(i,i+1,count);
    const d=(await charts()).at(-1);const plot=d.chart.plots[0];
    console.log('Native plot',JSON.stringify({...plot,series:undefined}).slice(0,340));
    picks.push({label,type,variant,names,tiles,position,anchor:d.anchor,plot:{...plot,series:undefined}});
  }
  await prove('U-D19',{galleries:picks.map(p=>[p.type,p.names,p.tiles])});
  await prove('U-D20',picks[0]);await prove('U-D21',{picks:picks.slice(1)});
  await open('C5','插入图表');await wait(panel+' canvas');
  const navigation='.sheet-chart-navigation';
  const categories=await evaluate('Array.from(document.querySelectorAll(".sheet-chart-navigation [data-chart]"),b=>b.dataset.chart)');
  assert.deepEqual(categories,['bar','horizontalBar','line','pie','area','scatter','radar','stock','combo']);
  const range=await t.text('.sheet-new-series');
  assert.match(range,/'Review'!A[34]:A21/u);
  await click(navigation+' [data-chart=line]');await click(navigation+' [data-variant=stacked]');
  assert.equal(await value(fields('图表类型')),'line');assert.equal(await value(fields('子类型')),'stacked');
  const sample=await visiblePixels(t,panel+' .sheet-chart-sample canvas');
  await shot('xlsx-complete-gallery');
  await click(panel+' '+t.button('取消'));assert.equal(await count(),4);
  await open('B3:C8','插入图表');await wait(panel+' canvas');
  await click(navigation+' [data-chart=line]');await click(navigation+' [data-variant=stacked]');
  await click(fields('图表位置'));await t.type('K31');await click(panel+' .primary-button');
  await roundtrip(4,5,count);
  await prove('U-D22',{categories,range,sample,committed:'line:stacked',position:'K31'});
  await t.finish(async native=>{
    const all=await charts();
    assert.equal(all.length,5);assert.equal(native.drawings.filter(d=>d.chart).length,5);
    const files=unzipSync(readFileSync(join(ctx.project,homeFixtures[0])));
    const xml=Object.entries(files).filter(([key])=>/^xl\/charts\/chart\d+\.xml$/u.test(key)).map(([,v])=>strFromU8(v));
    const expected=[/barChart[\s\S]*grouping val="stacked"/u,/lineChart[\s\S]*marker/u,/doughnutChart/u,/scatterStyle val="lineMarker"/u,/lineChart[\s\S]*grouping val="stacked"/u];
    for(const rule of expected)assert.ok(xml.some(item=>rule.test(item)),String(rule));
    return {plots:all.map(d=>d.chart.plots.map(p=>p.type)),xmlRules:expected.map(String)};
  });
}

export async function checkDashboardSource(ctx){
  const t=await homeTools(ctx,'dashboard-source');
  await t.select('C5');await t.click(tab);await t.click(t.tool('生成图表看板'));
  const panel='.form-popover';
  const range=await t.value(fields('来源区域（首行为标题，首列为类别）'));
  assert.equal(range,'A3:F21');
  assert.match(await t.text(panel),/新工作表/u);
  const preview='.sheet-dashboard-preview canvas';
  await t.wait(preview);const pixels=await visiblePixels(t,preview);
  await t.shot('xlsx-dashboard-current-table-preview');
  const count=async()=>(await source(t)).length;
  const before=await count();
  await t.click(panel+' button[type=submit]');
  await t.roundtrip(before,before+1,count);
  const summarize=async()=>{
    const dashboard=(await source(t)).find(s=>s.name==='图表看板');
    assert.ok(dashboard);
    return dashboard.drawings.filter(d=>d.chart).map(d=>[d.chart.title,d.chart.plots[0].series[0].values[0]]);
  };
  const readings=await summarize();
  console.log('Dashboard metrics',readings);
  assert.equal(readings.length,2);assert.equal(readings[0][0],'Reading');assert.equal(Number(readings[0][1]),17);
  assert.equal(readings[1][0],'Severity');assert.equal(Number(readings[1][1]),1);
  await t.shot('xlsx-dashboard-current-table-committed');
  await t.prove('U-D18',{range,pixels,readings,snapshot:true});
  await t.finish(async()=>{
    const recovered=await summarize();assert.deepEqual(recovered,readings);
    return {recovered,count:await count()};
  });
}
