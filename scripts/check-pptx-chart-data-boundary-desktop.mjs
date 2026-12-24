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
import { createHash } from 'node:crypto';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const name = 'pptx-093-embedded-and-linked-chart-data.pptx';
export const pptxChartDataBoundaryFixtures = [name];

const paper = page => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const object = (page, id) => paper(page) + ` [data-slide-shape="${id}"]`;
const ribbon = '.document-ribbon:not([hidden])';
const control = label => ribbon + ` button[aria-label="${label}"]:not(:disabled)`;
const popup = '.office-slide-chart-editor';
const preview = popup + ' .office-slide-chart-data-preview .office-chart';
const value = popup + ' input[aria-label="系列 1 · 数值 · 1"]';
const stage = '.office-slideshow[open] .office-slideshow-stage';

export async function checkPptxChartDataBoundaryDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const file = join(project, name);
  const original = unzipSync(readFileSync(file));
  const current = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.presentation.slides;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const chart = async page => (await current())[page - 1].elements.find(item => item.type === 'chart');
  const tab = text => hit(text, ribbon + ` [role="tab"][aria-label="${text}"]`);
  const visible = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const focus = (selector, witness) => until(() => evaluate(`document.activeElement === ${ui(selector)}`), witness).catch(async cause => {
    const actual = await evaluate(`({
      role: document.activeElement?.tagName, label: document.activeElement?.getAttribute('aria-label'),
      object: document.activeElement?.dataset.slideShape, target: ${ui(selector)}?.getAttribute('aria-label'),
    })`);
    throw new Error(JSON.stringify(actual), { cause });
  });
  const canvas = selector => evaluate(`${ui(selector)}?.toDataURL()`);
  const pixels = (selector, check, witness) => until(async () => {
    const raster = await canvas(selector);
    return raster?.length > 9000 && check(raster) ? raster : undefined;
  }, witness);
  const key = async (key, code, modifiers = 0) => {
    for (const type of ['rawKeyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code, modifiers });
    }
  };
  async function enterEdit() {
    await hit('edit the native fixture', '.document-mode[aria-label="编辑"]');
    await until(() => visible('.document-mode[aria-label="只读"]:not([aria-busy])'), 'finish opening PPTX editing');
  }
  const visit = async page => {
    const row = `.office-nav [data-slide-number="${page}"]`;
    await mouseClick(row);
    await until(() => evaluate(`${ui(row)}?.getAttribute('aria-current') === 'page' && Boolean(${ui(paper(page))})`),
      'use the matching native slide on the canvas');
  };
  const choose = async page => {
    const shape = object(page, (await chart(page)).id);
    await until(() => visible(shape + ' .office-chart'), 'paint the current slide chart');
    await evaluate(`${ui(shape)}.scrollIntoView({ block: 'nearest', inline: 'nearest' })`);
    await mouseClick(shape);
    await until(() => visible(shape + '.office-active-object'), 'select the originating chart');
    await tab('图表工具');
    return shape;
  };
  const openData = async label => {
    await mouseClick(control(label));
    await until(() => visible(popup), 'open the data area for the selected chart');
  };
  const closed = () => until(async () => !await visible(popup), 'dismiss the chart data area');
  const typeValue = async text => {
    await mouseClick(value);
    await evaluate(`${ui(value)}.select()`);
    await call('Input.insertText', { text });
  };
  const undo = label => hit(label, '.office-quick-actions ' + `button[aria-label="${label}"]:not(:disabled)`);

  await resize(1700, 1020);
  await openOffice(name, paper(1));
  await enterEdit();
  const before = await status();
  const originalEmbedded = await chart(1);
  const originalLinked = await chart(2);
  assert.equal(originalEmbedded.sourceWorkbook.kind, 'embedded');
  assert.equal(originalLinked.sourceWorkbook.kind, 'external');
  const target = await choose(1);
  const chartCanvas = target + ' .office-chart';
  const initial = await pixels(chartCanvas, () => true, 'rasterize the embedded chart before editing');
  const edit = '编辑图表数据';
  const inspect = '查看图表数据源';

  await openData(edit);
  assert.ok((await evaluate(`${ui(popup)}.innerText`)).includes('嵌入工作簿'));
  assert.equal(await evaluate(`${ui(popup)}.dataset.chartShape`), originalEmbedded.id);
  assert.equal(await canvas(preview), initial);
  const firstInput = popup + ' input[aria-label="标题"]';
  await focus(firstInput, 'a modal data editor focuses its initial field');
  await key('Tab', 9, 8);
  await focus(popup + ' button[type=submit]', 'reverse Tab stays within the modal chart editor');
  await key('Tab', 9);
  await focus(firstInput, 'Tab wraps within the modal chart editor');
  await typeValue('invalid');
  await mouseClick(popup + ' button[type=submit]');
  await until(() => evaluate(`${ui(popup + ' [role="alert"]')}?.textContent.includes('有效数值')`),
    'the original chart data field reports the invalid number');
  assert.equal(await canvas(preview), initial);
  assert.equal((await status()).revision, before.revision);
  await shot('pptx-093-invalid-chart-draft');
  await typeValue('37');
  const draft = await pixels(preview, raster => raster !== initial, 'preview the valid edit only in the current chart dialog');
  assert.equal(await canvas(chartCanvas), initial);
  await mouseClick(popup + ' button[aria-label="取消"]');
  await closed();
  await focus(control(edit), 'explicit Cancel returns to the ribbon entry');
  assert.equal((await status()).revision, before.revision);
  assert.deepEqual(await chart(1), originalEmbedded);

  await openData(edit);
  await typeValue('49');
  await pixels(preview, raster => raster !== initial, 'preview an uncommitted edit before a page selection change');
  await evaluate(`${ui('.office-nav [data-slide-number="2"]')}.click()`);
  await closed();
  await until(() => visible(paper(2)), 'the active canvas moved to slide two');
  assert.deepEqual(await chart(1), originalEmbedded);
  assert.deepEqual(await chart(2), originalLinked);
  assert.equal((await status()).revision, before.revision);

  const linkedTarget = await choose(2);
  const linkedCanvas = await pixels(linkedTarget + ' .office-chart', () => true, 'paint the linked source cache');
  await openData(inspect);
  const address = popup + ' input[aria-label="外部工作簿"]';
  await focus(address, 'focus the external workbook address');
  assert.equal(await evaluate(`${ui(address)}.value`), 'source-books/linked-chart-supply.xlsx');
  assert.equal(await evaluate(`${ui(address)}.readOnly`), true);
  assert.equal(await visible(popup + ' button[type=submit]'), false);
  assert.equal(await canvas(preview), linkedCanvas);
  await shot('pptx-093-linked-workbook-location');
  await key('Escape', 27);
  await closed();
  await focus(control(inspect), 'Escape returns to the external source entry');

  await visit(1);
  await choose(1);
  const point = await mousePoint(target);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'right', clickCount: 1 });
  await mouseClick('[role="menuitem"][aria-label="编辑图表数据"]');
  await until(() => visible(popup), 'open the same chart data from its canvas context menu');
  await key('Escape', 27);
  await closed();
  await focus(target, 'the canvas context editor returns to its chart');

  await openData(edit);
  await typeValue('37');
  assert.equal(await pixels(preview, raster => raster !== initial, 'show the final draft preview'), draft);
  await shot('pptx-093-embedded-data-preview');
  await mouseClick(popup + ' button[type=submit]');
  await closed();
  await until(async () => (await status()).cursor === before.cursor + 1 && (await chart(1)).series[0].values[0] === 37,
    'apply exactly one native chart data edit');
  await focus(control(edit), 'apply returns to the rebuilt ribbon command');
  assert.equal(await pixels(chartCanvas, raster => raster === draft, 'paint the committed draft on the selected chart'), draft);
  assert.deepEqual(await chart(2), originalLinked);
  await undo('撤销');
  await pixels(chartCanvas, raster => raster === initial, 'undo the edit in the actual chart');
  assert.deepEqual((await chart(1)).series[0].values, [14, 22, 18]);
  await undo('重做');
  await pixels(chartCanvas, raster => raster === draft, 'redo the edit in the actual chart');
  assert.deepEqual((await chart(1)).series[0].values, [37, 22, 18]);

  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  const changed = [...new Set([...Object.keys(original), ...Object.keys(saved)])].filter(part =>
    !original[part] || !saved[part] || Buffer.compare(original[part], saved[part]) !== 0).sort();
  assert.deepEqual(changed, [originalEmbedded.partPath, originalEmbedded.sourceWorkbook.partPath].sort());
  const workbook = unzipSync(saved[originalEmbedded.sourceWorkbook.partPath]);
  assert.match(strFromU8(workbook['xl/worksheets/sheet1.xml']), /<c r="B2"[^>]*><v>37<\/v><\/c>/u);
  await reopenSavedOffice(name, paper(1));
  assert.deepEqual((await chart(1)).series[0].values, [37, 22, 18]);
  assert.deepEqual((await chart(2)).series[0].values, [21, 13, 29]);
  assert.deepEqual((await chart(2)).sourceWorkbook, originalLinked.sourceWorkbook);
  await enterEdit();
  await tab('放映');
  await hit('play the reopened embedded chart', control('从头放映'));
  await pixels(stage + ' .office-chart', raster => raster === draft, 'the new values paint in the actual show');
  await shot('pptx-093-reopened-embedded-chart-in-show');
  await mouseClick('.office-slideshow[open] button[aria-label="下一页"]:not(:disabled)');
  await pixels(stage + ' .office-chart', raster => raster === linkedCanvas, 'the linked cached series still paint on slide two');
  await shot('pptx-093-reopened-linked-chart-in-show');
  await key('Escape', 27);

  if (savedChecklistSamples) {
    const hash = raster => createHash('sha256').update(raster).digest('hex');
    copyFileSync(file, join(savedChecklistSamples, 'pptx-093-chart-data-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-093-chart-data-proof.json'), JSON.stringify({
      before: [14, 22, 18], after: (await chart(1)).series[0].values, linked: originalLinked.sourceWorkbook,
      linkedValues: (await chart(2)).series[0].values, changed,
      raster: { before: hash(initial), previewAndEditedShow: hash(draft), linkedAndLinkedShow: hash(linkedCanvas) },
      validation: 'invalid input, explicit Cancel, Escape, Tab containment, page change, context menu, undo and redo',
    }, null, 2) + '\n');
  }
  passed('PPTX-093 PPTX-UI-025');
}

export const sharedChartFixtures = ['part','workbook'].map(name =>
  'regressions/chart-ownership/pptx-07-shared-chart-' + name + '.pptx');

export async function checkSharedChartDataDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const scope = popup + ' input[name="chart-data-scope"]';
  const visible = selector => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)');
  const info = async page => (await host.runtime.dispatch('document.preview', {
    id:await activeDocument(), view:'pptx-agent-ast', selector:{scope:'chart',page,shapeId:'5',detail:true},
  })).content.pptx.chart;
  const state = async () => Promise.all([2,3].map(async page => {
    const c = await info(page);
    return [c.series.points.items[0].value, c.sharedData?.references ?? 1];
  }));
  const verify = async expected => until(async () => {
    const current = await state();
    return JSON.stringify(current) === JSON.stringify(expected) && current;
  }, 'await both chart caches and their current ownership ' + JSON.stringify(expected));
  const receipts = [];
  for (const fixture of sharedChartFixtures) {
    const file = fixture.split('/').at(-1), path = join(project,file);
    const hash = () => createHash('sha256').update(readFileSync(path)).digest('hex');
    const row = {fixture, input:hash(), steps:[]};
    await resize(1700,1020);
    await openOffice(file,paper(1));
    const initial = [[42,2],[42,2]], together = [[97,2],[97,2]], local = [[74,1],[97,1]];
    await verify(initial);
    for (const [mode,change,before,after] of [['shared',97,initial,together],['selection',74,together,local]]) {
      const enter = '.document-mode[aria-label="编辑"]';
      if (await visible(enter)) await hit('edit source from the file tree',enter);
      await until(()=>visible('.document-mode[aria-label="只读"]:not([aria-busy])'),'enter editing');
      await mouseClick('.office-nav [data-slide-number="2"]');
      const shape = object(2,'5');
      await until(()=>visible(shape+' .office-chart'),'show the first chart');
      await mouseClick(shape);
      await until(()=>visible(shape+'.office-active-object'),'selected chart owns the inspector');
      await hit('chart tools',ribbon+' [role=tab][aria-label="图表工具"]');
      await mouseClick(control('编辑图表数据'));
      await until(()=>visible(scope),'shared data scope appears');
      assert.equal(await evaluate(ui(scope+':checked')+'.value'),'selection');
      if (mode === 'shared') {
        await mouseClick(scope+'[value="shared"]');
        await until(()=>evaluate(ui(scope+':checked')+'.value==="shared"'),'select the shared workbook scope');
      }
      await mouseClick(value);
      await evaluate(ui(value)+'.select()');
      await call('Input.insertText',{text:String(change)});
      await shot('checklist-pptx-shared-chart-'+mode);
      await mouseClick(popup+' button[type=submit]');
      await until(async()=>!await visible(popup),'apply the change as one transaction');
      await verify(after);
      for (const [label,expected] of [['撤销',before],['重做',after]]) {
        await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
        await verify(expected);
      }
      await saveDocument();
      const saved = mode+'-'+file;
      copyFileSync(path,join(savedChecklistSamples,saved));
      await reopenSavedOffice(file,paper(2));
      const checked = await verify(after);
      row.steps.push({mode,change,after:checked,saved,sha256:hash()});
    }
    receipts.push(row);
    await toggleMax(false);
  }
  writeFileSync(join(savedChecklistSamples,'shared-chart.json'),JSON.stringify(receipts,null,2)+'\n');
  passed('PPTX-AB04-P137-P138-live-shared-and-independent-charts');
}
