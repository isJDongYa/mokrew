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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const file = 'pptx-79-chart-compatibility-and-secondary-axis.pptx';
const page = index => '.office-center .document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const chart = index => page(index) + ' [data-slide-text-object="slide:5"] canvas.office-chart';
const ribbon = '.document-ribbon:not([hidden])';
const form = '.form-popover';
const partChoice = /<mc:Choice\b[^>]*>[\s\S]*?<\/mc:Choice>/u;
export const pptxChartCompatibilityFixtures = [file];

export async function checkPptxChartCompatibilityDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, valueOf, ui, hit, resize, shot, until, passed,
    toggleMax, project, savedChecklistSamples, waitForForm, activeDocument, host } = context;
  const ready = selector => until(() => evaluate(`Boolean(${ui(selector)})`),'render '+selector);
  const model = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.presentation;
  const seek = async (index,edit) => {
    if (edit) await hit('choose live native chart slide ' + index,'.office-nav [data-slide-number="'+index+'"]');
    else await valueOf('.document-reading-controls:not([hidden]) input[aria-label="页码"]',String(index));
    await ready(chart(index));
  };
  const features = () => evaluate(`(() => {
    const chart = ${ui(chart(2))};
    const pixels=chart.getContext('2d').getImageData(0,0,chart.width,chart.height).data;
    // Series 0 and 1 have explicit fills. Only the secondary line uses
    // the chart palette. Count the overridden palette entries separately.
    const counts=[0,0,0],overridden=[0,0];
    for (let at=0;at<pixels.length;at+=4) {
      if (pixels[at]===23 && pixels[at+1]===104 && pixels[at+2]===95) counts[0]++;
      if (pixels[at]===231 && pixels[at+1]===189 && pixels[at+2]===128) counts[1]++;
      if (pixels[at]===213 && pixels[at+1]===55 && pixels[at+2]===104) overridden[0]++;
      if (pixels[at]===35 && pixels[at+1]===119 && pixels[at+2]===72) overridden[1]++;
      if (pixels[at]===0 && pixels[at+1]===89 && pixels[at+2]===179) counts[2]++;
    }
    return {first:chart.dataset.valueAxisBounds,second:chart.dataset.secondaryAxisBounds,counts,overridden};
  })()`);
  const verifyPlots = async () => {
    const f=await features();
    assert.deepEqual([f.first,f.second],['0:75','10:100']);
    assert.ok(f.counts[0]>100 && f.counts[1]>100 && f.counts[2]>25,JSON.stringify(f.counts));
    assert.deepEqual(f.overridden,[0,0]);
    return f;
  };
  const nativeName = async (index,name) => {
    const selection=page(index)+' [data-slide-shape="5"]';
    await hit('select the chart itself',selection);
    await ready(selection+'.office-active-object');
    await hit('open actual chart object form',ribbon+' [role=tab][data-office-tab="shape"]');
    await hit('set the native chart name',ribbon+' button[aria-label="重命名对象"]:not(:disabled)');
    await valueOf(form+' input[aria-label="名称"]',name);
    await hit('apply the native chart edit',form+' button[type=submit]');
    await waitForForm();
    await until(async () => (await model()).slides[index-1].elements.find(item=>item.id==='5')?.name===name,'apply the loaded native chart name');
  };

  await resize(1580,980);
  await openOffice(file,page(1));
  await seek(2,false);
  const rendered=await verifyPlots();
  const sources=(await model()).slides[1].elements.find(item=>item.id==='5');
  assert.deepEqual(sources.seriesPaints,{'0':{color:'#17685F'},'1':{color:'#E7BD80'}});
  assert.deepEqual(sources.colorStyle.colors.map(c=>c.value),['D53768','237748','0059B3']);
  assert.equal(sources.compatibility.legacyDrawing.imageParts[0].partPath,'ppt/media/legacyIndicator.png');
  assert.equal(sources.stylePart.partPath,'ppt/slides/charts/survey-style.xml');
  await shot('checklist-pptx-79-native-secondary-axis-and-palette');
  const original=unzipSync(readFileSync(join(project,file)));
  await seek(3,false);
  assert.ok(await evaluate(ui(chart(3)) + '.getAttribute("aria-label").length > 0'));
  assert.deepEqual((await model()).slides[2].chartExtensions[0].extensionTypes,['column','pareto-line']);
  const fallbackPaint=await evaluate(ui(chart(3)) + '.toDataURL()');
  assert.match(fallbackPaint,/^data:image\/png;base64,/u);
  await shot('checklist-pptx-79-chart-ex-preserves-classic-rendered-fallback');

  await hit('edit the source presentation','.document-mode[aria-label="编辑"]');
  await seek(2,true);
  await hit('select the dual plot for axis editing',page(2)+' [data-slide-shape="5"]');
  await hit('chart tools for the combo chart',ribbon+' [data-office-tab="chart"]');
  const boundsButton=ribbon+' button[aria-label="次轴范围"]:not(:disabled)';
  await ready(boundsButton);
  await evaluate(`(() => {
    const button = ${ui(boundsButton)};
    const group = button.closest('[data-office-group="compact"]');
    if (group) group.querySelector('.office-group-trigger').click();
    button.click();
  })()`);
  await ready(form+' input[aria-label="最大值"]');
  await valueOf(form+' input[aria-label="最大值"]','130');
  await valueOf(form+' input[aria-label="主要单位"]','30');
  await hit('apply only secondary value axis',form+' button[type=submit]');
  await waitForForm();
  await until(()=>evaluate(ui(chart(2))+`?.dataset.secondaryAxisTicks === '10:40:70:100:130'`),'native secondary ticks reflect the chosen interval');
  assert.equal(await evaluate(ui(chart(2))+'.dataset.valueAxisBounds'),rendered.first);
  await shot('checklist-pptx-79-secondary-bounds');
  await hit('undo the secondary bounds','.office-quick-actions button[aria-label="撤销"]');
  await until(()=>evaluate(ui(chart(2))+`?.dataset.secondaryAxisBounds === '10:100'`),'restore original secondary bounds before preservation checks');
  await hit('redo the secondary bounds','.office-quick-actions button[aria-label="重做"]');
  await until(()=>evaluate(ui(chart(2))+`?.dataset.secondaryAxisTicks === '10:40:70:100:130'`),'redo only the secondary axis edit');
  assert.equal(await evaluate(ui(chart(2))+'.dataset.valueAxisBounds'),rendered.first);
  await hit('undo before the round trip','.office-quick-actions button[aria-label="撤销"]');
  await until(()=>evaluate(ui(chart(2))+`?.dataset.secondaryAxisBounds === '10:100'`),'restore original secondary bounds after redo');
  await nativeName(2,'Survey axes verified');
  await seek(3,true);
  await nativeName(3,'Compatible chart verified');
  await saveDocument();
  const saved=unzipSync(readFileSync(join(project,file)));
  for (const part of Object.keys(original)) if (!['ppt/slides/slide2.xml','ppt/slides/slide3.xml'].includes(part)) assert.deepEqual(saved[part],original[part],part);
  assert.equal(Buffer.from(saved['ppt/slides/slide3.xml']).toString().match(partChoice)?.[0],
    Buffer.from(original['ppt/slides/slide3.xml']).toString().match(partChoice)?.[0]);
  await reopenSavedOffice(file,page(1));
  await seek(2,false);
  const after=await verifyPlots();
  assert.deepEqual(after,rendered);
  const reopened=(await model()).slides[1].elements.find(item=>item.id==='5');
  assert.equal(reopened.name,'Survey axes verified');
  assert.deepEqual(reopened.compatibility,sources.compatibility);
  await seek(3,false);
  assert.equal(await evaluate(ui(chart(3)) + '.toDataURL()'),fallbackPaint);
  assert.equal((await model()).slides[2].elements.find(item=>item.id==='5').name,'Compatible chart verified');
  assert.deepEqual((await model()).slides[2].chartExtensions[0].series[1].values,[12,40,76,100]);
  await shot('checklist-pptx-79-reopened-chart-compatibility');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'comparison-79-chart-source-preserved.pptx'));
    writeFileSync(join(savedChecklistSamples,'comparison-79-chart-palette.json'),JSON.stringify({
      file,seriesPaints:sources.seriesPaints,palette:sources.colorStyle.colors,rendered,after,
      secondaryTicksAfterEditAndRedo:'10:40:70:100:130',fallbackIdentical:true,
    },null,2));
  }
  passed('PPTX-P114','PPTX-P186','PPTX-P187','PPTX-P188');
  await toggleMax(false);
}
