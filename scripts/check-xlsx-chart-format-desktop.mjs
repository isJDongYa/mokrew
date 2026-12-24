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
import { chartFormatFixture, dualChartTitle, elementsChartTitle, verifyChartFormatArchive } from './check-xlsx-chart-format.mjs';

export const chartFormatFixtures = [chartFormatFixture];

export async function checkXlsxChartFormat({ openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit,
  resize, toggleMax, valueOf, waitForForm, gridValue, project, savedChecklistSamples, passed, call, mouseClick }) {
  const native = join(project, chartFormatFixture);
  const grid = '.worksheet-grid';
  const plot = title => '.worksheet-drawing canvas[aria-label=' + JSON.stringify(title) + ']';
  const object = title => '.worksheet-drawing[aria-label=' + JSON.stringify(title) + ']';
  const form = label => '.form-popover [aria-label=' + JSON.stringify(label) + ']';
  const submit = '.form-popover button[type=submit]';
  const tab = '.document-ribbon [role=tab][data-office-tab="drawing"]';

  async function chartControl(title, label, values) {
    await hit('select the editable chart object ' + title, object(title));
    await hit('open the Chart Format ribbon', tab);
    await hit('open chart action ' + label, '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
    await until(() => evaluate('Boolean(' + ui(submit) + ')'), 'show real chart format fields for ' + label);
    for (const [field, value] of Object.entries(values)) await valueOf(form(field), value);
    await hit('apply native chart formatting', submit);
    await waitForForm();
  }
  // Fixture 88 uses xl/theme/theme1.xml accent1 #156082 and accent2 #E97132.
  async function painted(title) {
    const selector = ui(plot(title));
    await until(() => evaluate(selector + '?.dataset.valueAxisBounds'), 'paint chart ' + title);
    // Both anchors in fixture 88 are 4572000 × 2286000 EMU before the final drag.
    const box = await evaluate(`(() => {
      const chart = ${selector}, rect = chart.getBoundingClientRect();
      return {width:rect.width, height:rect.height, zoom:Number(getComputedStyle(chart.closest('.worksheet-panes')).zoom)};
    })()`);
    assert.ok(box.zoom > 0 && Math.abs(box.width - 480 * box.zoom) < 1 && Math.abs(box.height - 240 * box.zoom) < 1,
      JSON.stringify({title,box}));
    return evaluate(`(() => {
      const chart = ${selector}, w = chart.width, h = chart.height;
      const bytes = chart.getContext('2d').getImageData(0,0,w,h).data;
      const px = (x,y) => [...bytes.subarray((y*w+x)*4,(y*w+x)*4+3)];
      const region = (left,top,right,bottom,match) => {
        let count = 0;
        for (let y=top;y<bottom;y++) for (let x=left;x<right;x++) if (match(...px(x,y))) count++;
        return count;
      };
      return {left:chart.dataset.valueAxisBounds, right:chart.dataset.secondaryAxisBounds,
        description:chart.getAttribute('aria-description'), legendKey:px(541,55).join(','),
        firstBar:region(110,40,111,275,(r,g,b)=>r===21&&g===96&&b===130),
        rightTickInk:region(586,43,617,282,(r,g,b)=>r>=144&&r<=160&&g>=94&&g<=112&&b>=82&&b<=105),
        demandPoint:px(516,102).join(','),
        labelInk:region(85,48,483,252,(r,g,b)=>r>=35&&r<=43&&g>=50&&g<=59&&b>=69&&b<=80),
        uncertaintyInk:region(110,135,123,229,(r,g,b)=>r>=105&&r<=151&&g>=79&&g<=132&&b>=94&&b<=148) };
    })()`);
  }
  async function axisState(left, right, suffix) {
    const status = await painted(dualChartTitle);
    assert.equal(status.left,left);
    assert.equal(status.right,right);
    if (right) assert.ok(status.rightTickInk > 20, JSON.stringify(status));
    await shot('xlsx-88-dual-scale-' + suffix);
    return status;
  }
  async function elementState(suffix) {
    const state = await painted(elementsChartTitle);
    assert.equal(state.legendKey,'21,96,130');
    assert.equal(state.description,'Observed · Harbor · 4 · Delta · 8 · Ridge · 5 · Meadow · 7');
    assert.ok(state.labelInk > 45, JSON.stringify(state));
    assert.ok(state.uncertaintyInk > 30 && state.left === '0:10', JSON.stringify(state));
    await shot('xlsx-88-series-elements-' + suffix);
  }

  await resize(1710,1040);
  await openOffice(chartFormatFixture,grid);
  const original = readFileSync(native);
  await gridValue('Dual scale','A1');
  const baseline = await axisState('0:70',undefined,'original');
  await hit('open native chart editing','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'),'mount the editable workbook');
  await chartControl(dualChartTitle,'系列坐标轴',{数据系列:'1',坐标轴:'secondary'});
  const alternate = await axisState('0:10','0:70','secondary');
  assert.ok(alternate.firstBar > baseline.firstBar * 5, JSON.stringify({baseline,alternate}));
  await chartControl(dualChartTitle,'数值轴范围',{'最小值（空白为自动）':'2','最大值（空白为自动）':'14'});
  await chartControl(dualChartTitle,'次数值轴范围',{'最小值（空白为自动）':'10','最大值（空白为自动）':'90'});
  const bounds = await axisState('2:14','10:90','bounds');
  assert.ok(bounds.firstBar > 34 && bounds.firstBar < 45, JSON.stringify(bounds));
  assert.equal(bounds.demandPoint,'233,113,50');

  await gridValue('Series controls','A1');
  assert.equal((await painted(elementsChartTitle)).description,null);
  await chartControl(elementsChartTitle,'图例',{图例位置:'r'});
  const legend = await painted(elementsChartTitle);
  assert.equal(legend.legendKey,'21,96,130');
  assert.equal(legend.description,'Observed');
  await shot('xlsx-88-added-right-legend');

  await chartControl(elementsChartTitle,'数据标签',{标签位置:'t',显示数值:'yes',显示类别:'yes'});
  const labels = await painted(elementsChartTitle);
  assert.equal(labels.description,'Observed · Harbor · 4 · Delta · 8 · Ridge · 5 · Meadow · 7');
  assert.ok(labels.labelInk > legend.labelInk + 30, JSON.stringify({legend,labels}));
  await shot('xlsx-88-edited-data-labels');

  await chartControl(elementsChartTitle,'误差线',{正负固定误差:'2',显示端帽:'yes'});
  await elementState('written');
  await saveDocument();
  verifyChartFormatArchive(original,readFileSync(native));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(native,join(savedChecklistSamples,chartFormatFixture));
  }
  await reopenSavedOffice(chartFormatFixture,grid);
  await gridValue('Dual scale','A1');
  const reopened = await axisState('2:14','10:90','reopened');
  assert.deepEqual(reopened,bounds);
  await gridValue('Series controls','A1');
  await elementState('reopened');
  await hit('edit the saved chart through its drawing handles','button.document-mode[aria-label="编辑"]');
  const chart = object(elementsChartTitle);
  await until(()=>evaluate('Boolean('+ui(chart+' canvas')+')'),'the chart is selectable in edit mode');
  await mouseClick(chart);
  const grip = chart+' .worksheet-drawing-handle[data-x="right"][data-y="center"]';
  const beforeChart = await evaluate(ui(chart)+'.getBoundingClientRect().width');
  const from = await evaluate('(() => {const box='+ui(grip)+'.getBoundingClientRect();return { x:box.left+box.width/2,y:box.top+box.height/2 };})()');
  const to = {x:from.x+40,y:from.y};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
  await saveDocument();
  await reopenSavedOffice(chartFormatFixture,grid);
  await gridValue('Series controls','A1');
  await until(()=>evaluate(ui(plot(elementsChartTitle))+'?.getBoundingClientRect().width > '+(beforeChart+20)),
    'the chart edge was resized and retained after save');
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E258','XLSX-E259','XLSX-E261','XLSX-E262','XLSX-E263');
}
