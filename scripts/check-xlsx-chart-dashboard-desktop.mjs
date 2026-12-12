import assert from 'node:assert/strict';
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

  async function actualVisiblePlots(titles) {
    const charts = titles.map(plot);
    for (const [index,selector] of charts.entries()) await ready(selector,'paint '+titles[index]+' chart');
    const evidence = await evaluate(`(() => ${JSON.stringify(charts)}.map(selector => {
      const canvas=document.querySelector(selector), holder=canvas.parentElement;
      const box=holder.getBoundingClientRect();
      const data=canvas.getContext('2d').getImageData(65,40,545,228).data;
      let ink=0, hash=0;
      for (let index=0; index<data.length; index+=4) if (data[index]===66 && data[index+1]===121 && data[index+2]===181) {
        ink++; hash=(hash*31 + index)>>>0;
      }
      return { left:box.left, top:box.top, right:box.right, width:box.width, height:box.height, ink, hash };
    }))()`);
    assert.ok(evidence.every(plot=>plot.width>300 && plot.height>200 && plot.ink>500),JSON.stringify(evidence));
    assert.ok(evidence[0].right<=evidence[1].left && Math.abs(evidence[0].top-evidence[1].top)<1,JSON.stringify(evidence));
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
  await until(()=>evaluate(ui(nameBox)+'?.value === '+JSON.stringify(dashboardRange)),'select the real C4:F8 source range');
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
  const initial = await actualVisiblePlots(['Flow rate','Reserve']);
  await shot('xlsx-122-native-dashboard-original');

  await hit('follow the underlying worksheet source link',cell('B3')+' [data-hyperlink-kind="internal"]');
  await until(()=>evaluate(ui(cell('C4')+'.worksheet-active-cell')+'?.textContent.trim() === "Station"'),'reach the apostrophe-named source worksheet');
  await edit('D4','Verified flow');
  await edit('D5','20');
  await gridValue(dashboardSource,'E5','40');
  await gridValue(dashboardTitle,'B1',dashboardTitle);
  const live = await actualVisiblePlots(['Verified flow','Reserve']);
  assert.ok(live.every((item,index)=>item.hash!==initial[index].hash),JSON.stringify({initial,live}));

  await hit('return to the Insert ribbon',tab('插入'));
  await hit('refresh all local native chart caches',button('刷新当前工作表图表'));
  await saveDocument();
  assertDashboardPackage(original,readFileSync(path));
  await reopenSavedOffice(dashboardFixture,grid);
  await gridValue(dashboardTitle,'B1',dashboardTitle);
  assert.deepEqual(await actualVisiblePlots(['Verified flow','Reserve']),live);
  await shot('xlsx-122-native-dashboard-refreshed-and-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,dashboardFixture));
  }
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E274');
}
