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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { assertMiniChartPackage, assertVendorSparklinePackage, miniChartFixture, vendorSparklineFixture } from './check-xlsx-mini-charts.mjs';

export const miniChartFixtures = [miniChartFixture,vendorSparklineFixture];

export async function checkXlsxMiniCharts({openOffice,reopenSavedOffice,saveDocument,evaluate,ui,until,shot,hit,
  resize,toggleMax,valueOf,waitForForm,pressEnter,project,savedChecklistSamples,passed,gridValue}) {
  const path = join(project,miniChartFixture);
  const original = readFileSync(path);
  const grid = '.worksheet-grid:not([hidden])';
  const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
  const spark = (ref,type) => cell(ref) + ' canvas.worksheet-sparkline[data-sparkline-type=' + JSON.stringify(type) + ']';
  const chart = '.worksheet-drawing canvas[aria-label="Actual survey totals"]';
  const tab = label => '.document-ribbon [role=tab][aria-label='+JSON.stringify(label)+']';
  const button = label => '.document-ribbon button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const form = label => '.form-popover [aria-label='+JSON.stringify(label)+']';
  const submit = '.form-popover button[type=submit]';
  const ready = (selector,detail) => until(()=>evaluate('Boolean('+ui(selector)+')'),detail);

  async function sparkPixels(type) {
    for (const ref of ['H11','H12']) await ready(spark(ref,type),'paint '+type+' sparkline at '+ref);
    const samples = await evaluate(`['H11','H12'].map(ref=>{
      const grid=document.querySelector(${JSON.stringify(grid)});
      const cell=grid.querySelector('[data-cell="'+ref+'"]');
      const canvas=cell.querySelector('.worksheet-sparkline');
      const width=canvas.width, height=canvas.height;
      const pixels=canvas.getContext('2d').getImageData(0,0,width,height).data;
      let ink=0;
      for(let index=3;index<pixels.length;index+=4) if(pixels[index]>135) ink++;
      const p=canvas.getBoundingClientRect(), c=cell.getBoundingClientRect();
      return {ink, positioned:p.width>40 && p.left>=c.left && p.right<=c.right && p.top>=c.top && p.bottom<=c.bottom,
        formula:canvas.getAttribute('aria-label')};
    })`);
    for (const [index,item] of samples.entries()) {
      const row = 11+index;
      assert.match(item.formula,new RegExp('!B'+row+':E'+row+'$','u'));
      assert.ok(item.positioned && item.ink>40,JSON.stringify(samples));
    }
    return samples.map(item=>item.ink);
  }
  async function chartPaint(name) {
    await until(()=>evaluate(ui(chart)+'?.getAttribute("aria-description") === '+JSON.stringify(name)),'paint chart legend '+name);
    return evaluate(`(() => {
      const canvas=${ui(chart)}, paint=canvas.getContext('2d');
      const measure = (left,top,width,height) => {
        const pixels=paint.getImageData(left,top,width,height).data;
        let ink=0, hash=7;
        for(let index=0;index<pixels.length;index+=4) {
          const r=pixels[index],g=pixels[index+1],b=pixels[index+2];
          // The workbook's first theme accent is #156082.
          if(r===21&&g===96&&b===130) ink++;
          hash=(hash*31+r+g*257+b*65537)>>>0;
        }
        return {ink,hash};
      };
      return {series:measure(74,45,510,201).ink, gap:measure(374,45,70,201).ink, legend:measure(73,290,220,25).hash};
    })()`);
  }
  async function active(ref) {
    await pressEnter('.worksheet-formula-editing input:first-child',ref);
    await ready(cell(ref)+'.worksheet-active-cell','select grid cell '+ref);
  }
  async function type(label) {
    await hit('open current embedded chart tools',tab('迷你图工具'));
    await hit('change group type to '+label,button(label));
  }

  await resize(1710,1050);
  await openOffice(miniChartFixture,grid);
  const before = await chartPaint('Obsolete series name');
  assert.ok(before.series > 100 && before.gap===0,JSON.stringify(before));
  await shot('xlsx-102-old-chart-cache');
  await hit('start the actual native spreadsheet editor','button.document-mode[aria-label="编辑"]');
  await ready('.worksheet-formula-editing','render editable worksheet');
  await active('H11');
  await hit('open the Insert ribbon',tab('插入'));
  await hit('insert a local native mini-chart group',button('插入迷你图'));
  await ready(submit,'open sparkline source and destination controls');
  await valueOf(form('数据区域'),"'Route data'!B11:E12");
  await valueOf(form('放置区域'),'H11:H12');
  assert.equal(await evaluate('Boolean('+ui('.form-popover form[data-sparkline-type=line]')+')'),true);
  await hit('store native sparkline records',submit);
  await waitForForm();
  const line = await sparkPixels('line');
  await shot('xlsx-102-inserted-native-line-sparklines');
  await active('H11');
  await type('盈亏');
  const win = await sparkPixels('stacked');
  assert.ok(win.every((value,index)=>value>line[index]*1.5),JSON.stringify({win,line}));
  await shot('xlsx-102-native-win-loss-sparklines');
  await active('H12');
  await type('柱形');
  const column = await sparkPixels('column');
  assert.ok(column.every((value,index)=>value>line[index]*1.3 && value!==win[index]),JSON.stringify({column,win,line}));
  await hit('select the real worksheet chart object','.worksheet-drawing[aria-label="Route totals chart"]');
  await hit('open chart tools',tab('绘图工具'));
  await hit('refresh chart data from the authored cells',button('刷新图表数据'));
  const refreshed = await chartPaint('Measured load');
  assert.ok(refreshed.series>100 && refreshed.gap===0 && refreshed.legend!==before.legend,JSON.stringify({before,refreshed}));
  await saveDocument();
  assertMiniChartPackage(original,readFileSync(path));
  await reopenSavedOffice(miniChartFixture,grid);
  assert.deepEqual(await sparkPixels('column'),column);
  assert.deepEqual(await chartPaint('Measured load'),refreshed);
  await shot('xlsx-102-native-mini-charts-and-cache-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,miniChartFixture));
  }
  await toggleMax(false);
  passed('XLSX-E266','XLSX-E267','XLSX-E268');

  const vendorPath = join(project,vendorSparklineFixture);
  const authored = readFileSync(vendorPath);
  const vendorCharts = [spark('A2','line'),spark('A3','column')];
  async function vendorPixels() {
    return evaluate(`(${JSON.stringify(vendorCharts)}).map(selector=>{
      const canvas=document.querySelector(selector);
      if(!canvas || canvas.getAttribute('aria-label')!=='Sheet1!B1:M1') return null;
      const dimensions=canvas.getBoundingClientRect(), owner=canvas.closest('td').getBoundingClientRect();
      if(!dimensions.width || !dimensions.height || dimensions.left<owner.left || dimensions.right>owner.right
        || dimensions.top<owner.top || dimensions.bottom>owner.bottom) return null;
      const pixels=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
      let ink=0, hash=2166136261;
      for(let index=0;index<pixels.length;index++){
        if(index%4===3 && pixels[index]>100) ink++;
        hash=Math.imul(hash^pixels[index],16777619)>>>0;
      }
      return ink>10 ? hash : null;
    })`);
  }
  await openOffice(vendorSparklineFixture,grid);
  await gridValue('Sheet1','B1','4');
  let painted;
  await until(async()=> (painted=await vendorPixels()).every(value=>value!==null), 'paint the original Excel line and column extensions in A2 and A3');
  await shot('xlsx-131-excel-vendor-chart-opened');
  await hit('edit the Excel sparkline input','button.document-mode[aria-label="编辑"]');
  await ready('.worksheet-formula-editing','render editable Excel workbook');
  await active('B1');
  await pressEnter('.worksheet-formula-editing .worksheet-formula-input','20');
  await gridValue('Sheet1','B1','20');
  let updated;
  await until(async()=> (updated=await vendorPixels()).every((value,index)=>value!==null && value!==painted[index]),
    'the native Excel extension paints its new values after editing B1');
  await saveDocument();
  assertVendorSparklinePackage(authored,readFileSync(vendorPath));
  await reopenSavedOffice(vendorSparklineFixture,grid);
  await gridValue('Sheet1','B1','20');
  await until(async()=> (await vendorPixels()).every((value,index)=>value===updated[index]),
    'the reopened Excel extension paints both edited sparklines at their original cells');
  await shot('xlsx-131-excel-vendor-chart-reopened');
  if (savedChecklistSamples) copyFileSync(vendorPath,join(savedChecklistSamples,vendorSparklineFixture));
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-P252','XLSX-P253','XLSX-R061','XLSX-V516');
}
