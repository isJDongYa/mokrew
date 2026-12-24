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
import { strFromU8, unzipSync } from 'fflate';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { assertDashboardPackage, dashboardFixture, dashboardRange, dashboardSource, dashboardTitle } from './check-xlsx-chart-dashboard.mjs';

export const chartDashboardFixtures = [dashboardFixture];

export async function checkXlsxChartDashboard({ openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until,
  shot, hit, resize, toggleMax, valueOf, waitForForm, pressEnter, project, savedChecklistSamples, gridValue, passed }) {
  const path = join(project,dashboardFixture), original = readFileSync(path);
  const grid = '.worksheet-grid:not([hidden])';
  const nameBox = '.worksheet-formula-editing input:first-child';
  const formula = '.worksheet-formula-editing .worksheet-formula-input';
  const ribbon = '.document-ribbon:not([hidden])';
  const button = label => ribbon+' button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const tab = label => ribbon+' [role=tab][aria-label='+JSON.stringify(label)+']';
  const sheetTab = label => '.worksheet-tab[aria-label='+JSON.stringify(label)+']';
  const form = label => '.form-popover [aria-label='+JSON.stringify(label)+']';
  const submit = '.form-popover button[type=submit]';
  const cell = ref => grid+' td[data-cell='+JSON.stringify(ref)+']';
  const plot = label => grid+' .worksheet-drawing[data-chart-preview="painted"] canvas[aria-label='+JSON.stringify(label)+']';
  const ready = (selector,detail) => until(()=>evaluate('Boolean('+ui(selector)+')'),detail);

  // Read accent1 from the fixture. #4279b5 is only a fallback for unthemed charts.
  const theme = strFromU8(unzipSync(original)['xl/theme/theme1.xml']);
  const accent = theme.match(/<a:accent1>\s*<a:srgbClr\s+val="([\da-f]{6})"/iu)?.[1];
  assert.equal(accent?.toUpperCase(),'156082','fixture theme accent1');
  const beforeEdit = [[6,12,9,15],[12,24,null,30]];
  const afterEdit = [[20,12,9,15],[40,24,null,30]];

  async function actualVisiblePlots(titles,values) {
    const charts = titles.map(plot);
    for (const [index,selector] of charts.entries()) await ready(selector,'paint '+titles[index]+' chart');
    const evidence = await evaluate(`(() => ${JSON.stringify(charts)}.map(selector => {
      const canvas = document.querySelector(selector);
      const box = canvas.getBoundingClientRect();
      const {width,height} = canvas;
      const data = canvas.getContext('2d').getImageData(0,0,width,height).data;
      const columns = new Uint32Array(width);
      let ink=0, hash=0;
      for (let i=0; i<data.length; i+=4) {
        const rgb = (data[i]<<16) | (data[i+1]<<8) | data[i+2];
        if (data[i+3]!==255 || rgb!==${parseInt(accent,16)}) continue;
        columns[(i/4)%width]++;
        ink++; hash=(hash*31+i)>>>0;
      }
      const bars = [];
      for (let x=0; x<width; x++) {
        if (!columns[x]) continue;
        if (!columns[x-1]) bars.push({left:x,width:0,height:0});
        const bar = bars.at(-1);
        bar.width++;
        bar.height = Math.max(bar.height,columns[x]);
      }
      return {left:box.left,top:box.top,right:box.right,width:box.width,height:box.height,
        visible:box.left>=0 && box.top>=0 && box.bottom<=innerHeight && box.right<=innerWidth,
        pixels:[width,height],bounds:canvas.dataset.valueAxisBounds,bars,ink,hash};
    }))()`);
    console.log('Dashboard accent1',accent,JSON.stringify(evidence));
    assert.ok(evidence.every(plot=>plot.visible && plot.width>300 && plot.height>200 && plot.ink>500),JSON.stringify(evidence));
    assert.ok(evidence[0].right<=evidence[1].left && Math.abs(evidence[0].top-evidence[1].top)<1,JSON.stringify(evidence));
    for (const [index,chart] of evidence.entries()) {
      // The fixture has no legend. Logical plot bounds are x=58..617 and y=45..273
      // inside the bitmap, independently of the worksheet's CSS layout.
      const categories = values[index];
      const maximum = Math.max(...categories);
      const points = categories.flatMap((value,slot)=>value===null ? [] : [{value,slot}]);
      assert.deepEqual(chart.pixels,[640,320]);
      assert.equal(chart.bounds,'0:'+maximum);
      assert.equal(chart.bars.length,points.length,JSON.stringify(chart));
      for (const [j,{slot,value}] of points.entries()) {
        const bar = chart.bars[j];
        const center = 58+(slot+.5)*(617-58)/categories.length;
        // Ignore antialiased edges. Reserve's missing third point must leave a gap.
        assert.ok(bar.width>=28 && bar.width<=30,JSON.stringify(chart));
        assert.ok(Math.abs(bar.left+bar.width/2-center)<=1,JSON.stringify(chart));
        assert.ok(Math.abs(bar.height-(273-45)*value/maximum)<=1,JSON.stringify(chart));
      }
    }
    return evidence.map(({hash,ink})=>({hash,ink}));
  }
  async function edit(address,value) {
    await pressEnter(nameBox,address);
    await ready(cell(address)+'.worksheet-active-cell','select source cell '+address);
    await pressEnter(formula,value);
    await gridValue(dashboardSource,address,value);
  }

  await resize(1720,1060);
  await openOffice(dashboardFixture,grid);
  await gridValue(dashboardSource,'C4','Station');
  await hit('open native workbook editing','button.document-mode[aria-label="编辑"]');
  await ready(nameBox,'establish the editable grid');
  await pressEnter(nameBox,dashboardRange);
  await until(()=>evaluate(ui(nameBox)+'?.value === '+JSON.stringify(dashboardRange.split(':')[0])),'select the real C4:F8 source range');
  await hit('open the Insert ribbon',tab('插入'));
  await hit('create a native worksheet chart dashboard',button('生成图表看板'));
  await ready(submit,'show the captured source and dashboard title');
  assert.equal(await evaluate(ui(form('来源区域（首行为标题，首列为类别）'))+'.value'),dashboardRange);
  await valueOf(form('看板工作表名称'),dashboardTitle);
  await hit('insert linked DrawingML charts on a dashboard sheet',submit);
  await waitForForm();
  await ready(sheetTab(dashboardTitle)+'[aria-selected=true]','open the newly created dashboard tab');
  await until(()=>evaluate(ui(grid+"[data-gridlines=false] "+'td[data-cell="B1"]')+'?.textContent.trim() === '+JSON.stringify(dashboardTitle)),
    'paint the native dashboard heading with gridlines hidden');
  const initial = await actualVisiblePlots(['Flow rate','Reserve'],beforeEdit);
  await shot('xlsx-122-native-dashboard-original');

  await hit('follow the underlying worksheet source link',cell('B3')+' [data-hyperlink-kind="internal"]');
  await until(()=>evaluate(ui(cell('C4')+'.worksheet-active-cell')+'?.textContent.trim() === "Station"'),'reach the apostrophe-named source worksheet');
  await edit('D4','Verified flow');
  await edit('D5','20');
  await gridValue(dashboardSource,'E5','40');
  await gridValue(dashboardTitle,'B1',dashboardTitle);
  const live = await actualVisiblePlots(['Verified flow','Reserve'],afterEdit);
  assert.ok(live.every((item,index)=>item.hash!==initial[index].hash),JSON.stringify({initial,live}));

  await hit('return to the Insert ribbon',tab('插入'));
  await hit('refresh all local native chart caches',button('刷新当前工作表图表'));
  await saveDocument();
  assertDashboardPackage(original,readFileSync(path));
  await reopenSavedOffice(dashboardFixture,grid);
  await gridValue(dashboardTitle,'B1',dashboardTitle);
  assert.deepEqual(await actualVisiblePlots(['Verified flow','Reserve'],afterEdit),live);
  await shot('xlsx-122-native-dashboard-refreshed-and-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,dashboardFixture));
  }
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E274');
}
