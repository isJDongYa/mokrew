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
import { unzipSync } from 'fflate';

const readFixture = 'pptx-07-tables-and-charts.pptx';
const editedFixture = 'pptx-98-native-chart-series-sources.pptx';
const sourceRange = "'Review Data'!$D$2:$D$4";
const nameRange = "'Review Data'!$D$1";
const correction = [46, 47, 58];
const paper = number => `.document-body .slide-surface[data-document-page="${number}"]:not([hidden])`;
const canvas = number => paper(number) + ' .office-chart';
const shape = number => paper(number) + ' .slide-shape[data-slide-shape]:has(.office-chart)';
const action = label => `.document-ribbon:not([hidden]) button[aria-label="${label}"]:not(:disabled)`;

export const pptxNativeChartSeriesFixtures = [readFixture, 'regressions/' + editedFixture];

export async function checkPptxNativeChartSeriesDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, waitForForm } = context;
  const initialize = async () => {
    const reader = '.document-mode[aria-label="编辑"]';
    if (await evaluate(`Boolean(${ui(reader)})`)) await hit('enter presentation edit mode', reader);
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'the chart editor is ready');
  };
  const openSlide = async (number = 2) => {
    const navigation = `.office-nav [data-slide-number="${number}"]`;
    await hit(`select slide ${number}`, navigation);
    await until(() => evaluate(`Boolean(${ui(navigation + '[aria-current="page"]')} && ${ui(paper(number))})`),
      `slide ${number} becomes active in the editor`);
  };
  const chooseChart = async () => {
    await openSlide();
    await until(() => evaluate(`Boolean(${ui(shape(2))})`), 'the chart is editable on the active slide');
    await evaluate(`${ui(shape(2))}.scrollIntoView({ block: 'nearest', inline: 'nearest' })`);
    await mouseClick(shape(2));
    await until(() => evaluate(`Boolean(${ui(shape(2) + '.office-active-object')})`), 'the native chart becomes the active object');
    await hit('open Chart Tools ribbon', '[role=tab][aria-label="图表工具"]');
  };
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const chart = async () => (await deck()).slides[1].elements.find(node => node.type === 'chart');
  const query = async (options = {}) => {
    const id = await activeDocument();
    const page = (await deck()).slides[1];
    const target = page.elements.find(node => node.type === 'chart');
    return (await host.runtime.dispatch('document.preview', { id, view: 'pptx-agent-ast',
      selector: { scope: 'chart', slideId: page.id, shapeId: target.id, ...options } })).content.pptx.chart;
  };
  const pixels = () => evaluate(`${ui(canvas(2))}?.toDataURL()`);
  const rendered = (previous, message) => until(async () => {
    const raster = await pixels();
    return raster && raster !== previous && raster.length > 12000 ? raster : undefined;
  }, message);
  const editForm = async (label, fields) => {
    await hit(label, action(label));
    const form = '.form-popover form';
    for (const [label, text] of Object.entries(fields)) {
      const input = `${form} input[aria-label="${label}"]`;
      await until(() => evaluate(`Boolean(${ui(input)})`), `field ${label}`);
      await evaluate(`${ui(input)}.focus(); ${ui(input)}.select()`);
      await call('Input.insertText', { text });
    }
    await evaluate(`${ui(form)}.requestSubmit()`);
    await waitForForm();
  };
  const assertChartOnly = (source, result, part, workbook) => {
    const before = unzipSync(source), after = unzipSync(result);
    assert.deepEqual(Object.keys(before).sort(), Object.keys(after).sort());
    assert.deepEqual(Object.keys(before).filter(name => Buffer.compare(before[name], after[name]) !== 0), [part]);
    assert.deepEqual(after[workbook], before[workbook]);
  };
  const record = (path, tag) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(path, join(savedChecklistSamples, `pptx-98-${tag}-desktop-reopened.pptx`));
  };

  await resize(1620, 990);
  await openOffice(readFixture, paper(1));
  await initialize();
  await openSlide();
  await rendered(undefined, 'chart actually paints its original cached data');
  const native = await query({ limit: 2 });
  assert.deepEqual([native.series.nameFormula, native.series.categoryFormula, native.series.valueFormula],
    ["'Chart Data'!$B$1", "'Chart Data'!$A$2:$A$4", "'Chart Data'!$B$2:$B$4"]);
  assert.deepEqual(native.series.sources.values.cache.points.items, [{ index: 0, text: '42' }, { index: 1, text: '38' }]);
  assert.deepEqual(native.source, { kind: 'embedded', relationshipId: 'rId1', partPath: 'ppt/embeddings/fixture-chart-1.xlsx' });
  await shot('checklist-pptx-07-chart-source-cache-and-workbook');
  passed('PPTX-P183', 'PPTX-P184', 'PPTX-P185');
  await toggleMax(false);

  const file = join(project, editedFixture);
  const authored = readFileSync(file);
  await openOffice(editedFixture, paper(1));
  await initialize();
  await chooseChart();
  const before = await rendered(undefined, 'source chart on the slide before retargeting');
  const original = await chart();
  await editForm('系列源区域', { '数值区域（含工作表名）': sourceRange });
  await until(async () => (await query()).series.valueFormula === sourceRange, 'retargeted formula visible in the current Agent AST');
  assert.deepEqual((await query()).series.points.items.map(item => item.value), correction);
  assert.deepEqual((await chart()).series[1], original.series[1]);
  const updated = await rendered(before, 'the real chart pixels changed after reading the new range');
  await shot('checklist-pptx-98-source-range-live');
  await saveDocument();
  const firstSave = readFileSync(file);
  assertChartOnly(authored, firstSave, original.partPath, original.sourceWorkbook.partPath);
  await reopenSavedOffice(editedFixture, paper(1));
  await initialize();
  await chooseChart();
  assert.deepEqual((await chart()).series[0].values, correction);
  assert.equal(await rendered(undefined, 'the retargeted series renders on cold reopen'), updated);
  await shot('checklist-pptx-98-source-range-reopened');
  record(file, 'series-source');
  passed('PPTX-E239');

  await editForm('新增数据系列', { '名称单元格（含工作表名）': nameRange, '数值区域（含工作表名）': sourceRange });
  await until(async () => (await query()).seriesCount === 3, 'additional workbook series publishes to the live AST');
  const appended = await query({ seriesIndex: 2 });
  assert.equal(appended.series.name, 'Corrected');
  assert.deepEqual(appended.series.points.items.map(item => item.value), correction);
  const expanded = await rendered(updated, 'the extra series changes the actual canvas');
  await shot('checklist-pptx-98-series-insert-live');
  await saveDocument();
  assertChartOnly(firstSave, readFileSync(file), original.partPath, original.sourceWorkbook.partPath);
  await reopenSavedOffice(editedFixture, paper(1));
  await initialize();
  await openSlide();
  assert.equal((await chart()).series.length, 3);
  assert.deepEqual((await chart()).series[2].values, correction);
  assert.equal(await rendered(undefined, 'the added third series renders on cold reopen'), expanded);
  await shot('checklist-pptx-98-series-insert-reopened');
  record(file, 'series-insertion');
  passed('PPTX-E264');
}
