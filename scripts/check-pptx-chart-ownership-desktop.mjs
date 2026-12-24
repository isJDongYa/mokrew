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
import { copyFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const file = 'pptx-07-tables-and-charts.pptx';
export const pptxChartOwnershipFixtures = [file];
const reader = '.document-reading-controls:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const target = index => '.document-body [data-document-page="' + index + '"]:not([hidden])';
const drawing = index => target(index) + ' [data-slide-shape="5"]';
const plot = index => target(index) + ' [data-slide-text-object="slide:5"] canvas.office-chart';
const form = '.form-popover';
const tab = caption => ribbon + ' [role=tab][aria-label=' + JSON.stringify(caption) + ']';

export async function checkPptxChartOwnershipDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf, waitForForm, mouseClick } = context;
  const ready = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const chart = (model, index) => model.slides[index - 1]?.elements.find(item => item.id === '5' && item.type === 'chart');

  async function go(index, reading = false) {
    if (reading) {
      const picker = reader + ' .slide-picker';
      await ready(picker, 'open the reader slide chooser');
      await valueOf(picker, String(index));
    }
    else {
      const { revision } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
      await ready('.document-body .slide-surface:not([hidden])[data-document-revision="' + revision + '"]',
        'load the current native revision before navigating');
      await hit('go to chart slide ' + index, '.office-nav [data-slide-number="' + index + '"]');
    }
    await ready(plot(index), 'paint chart canvas on slide ' + index);
    await ready(target(index) + '[data-document-revision]', 'finish rendering chart slide ' + index);
  }

  async function editChart(index, firstValue) {
    await go(index);
    await hit('select the editable chart', drawing(index));
    await hit('open chart tools', tab('图表工具'));
    const control = ribbon + ' button[aria-label="编辑图表数据"]:not(:disabled)';
    await until(() => evaluate(`(() => {
      const button = ${ui(control)};
      if (!button) return false;
      button.click();
      return true;
    })()`), 'open the native chart data grid');
    const field = form + ' input[aria-label="系列 1 · 数值 · 1"]';
    await ready(field, 'show the first cell of the series value column');
    await mouseClick(form + ' [data-source-address="Chart Data!C3"]');
    const source = await evaluate(`(() => {
      const grid = ${ui(field)}.closest('form');
      const c3 = grid.querySelector('[data-source-address="Chart Data!C3"]');
      const clip = new DataTransfer();
      clip.setData('text/plain', '67\\t99');
      c3.dispatchEvent(new ClipboardEvent('paste', { clipboardData:clip, cancelable:true, bubbles:true }));
      return [${ui(field)}.dataset.sourceAddress,c3.value,
        grid.parentNode.querySelector('.office-slide-chart-data-source').textContent];
    })()`);
    assert.deepEqual(source,['Chart Data!B2','35','嵌入工作簿 · Chart Data!C3']);
    await valueOf(field, String(firstValue));
    await hit('edit the embedded chart values', form + ' button[type=submit]');
    await waitForForm();
    await until(async () => chart(await deck(), index)?.series[0].values[0] === firstValue, 'verify edited values in the current AST');
  }

  const pixels = index => evaluate(ui(plot(index)) + '.toDataURL()');
  await resize(1640, 990);
  await openOffice(file, target(1));
  await hit('enter native Slide editing', 'button.document-mode[aria-label="编辑"]');
  await ready('button.document-mode[aria-label="只读"]:not([aria-busy])', 'finish entering the native slide editor');
  await editChart(2, 71);
  await hit('open the slide commands', tab('开始'));
  await hit('duplicate the currently edited slide', ribbon + ' button[aria-label="复制幻灯片"]:not(:disabled)');
  const copyIndex = 4;
  await until(async () => chart(await deck(), copyIndex)?.series[0].values[0] === 71, 'copy the exact unsaved chart snapshot');
  await editChart(2, 124);
  await editChart(copyIndex, 98);
  assert.deepEqual([chart(await deck(), 2).series[0].values[0], chart(await deck(), copyIndex).series[0].values[0]], [124, 98]);
  await saveDocument();
  await reopenSavedOffice(file, target(1));
  if (await evaluate(ui(reader + ' button[aria-label="单页查看"]') + '?.getAttribute("aria-pressed")') !== 'true') {
    await hit('read one full page at a time', reader + ' button[aria-label="单页查看"]');
  }

  await go(2, true);
  const source = await pixels(2);
  await shot('pptx-07-native-chart-source-reopened');
  await go(copyIndex, true);
  const copy = await pixels(copyIndex);
  await shot('pptx-07-native-chart-copy-reopened');
  assert.notEqual(source, copy, 'the actual rendered charts show their different saved values');
  const reopened = await deck();
  const a = chart(reopened, 2);
  const b = chart(reopened, copyIndex);
  assert.deepEqual([a.series[0].values[0], b.series[0].values[0]], [124, 98]);
  assert.notEqual(a.partPath, b.partPath);
  assert.notEqual(a.sourceWorkbook.partPath, b.sourceWorkbook.partPath);
  if (savedChecklistSamples) {
    copyFileSync(join(project, file), join(savedChecklistSamples, 'pptx-07-chart-ownership-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-07-chart-ownership-desktop.json'),
      JSON.stringify([a, b].map(item => ({ id: item.id, part: item.partPath, workbook: item.sourceWorkbook, series: item.series })), null, 2) + '\n');
  }
  passed('PPTX-E046', 'PPTX-E245', 'PPTX-E246');
}
