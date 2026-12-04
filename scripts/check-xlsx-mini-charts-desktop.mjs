import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { assertMiniChartPackage, miniChartFixture } from './check-xlsx-mini-charts.mjs';

export const miniChartFixtures = [miniChartFixture];

export async function checkXlsxMiniCharts({openOffice,reopenSavedOffice,saveDocument,evaluate,ui,until,shot,hit,
  resize,toggleMax,valueOf,waitForForm,pressEnter,project,savedChecklistSamples,passed}) {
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
          if(r===66&&g===121&&b===181) ink++;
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
    await hit('open current embedded chart tools',tab('迷你图'));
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
  await valueOf(form('类型'),'line');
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
  await hit('open chart tools',tab('图表格式'));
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
  await resize(1280,900);
  passed('XLSX-E266','XLSX-E267','XLSX-E268');
}
