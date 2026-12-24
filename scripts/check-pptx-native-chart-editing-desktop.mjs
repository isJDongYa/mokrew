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
import { strFromU8, unzipSync } from 'fflate';

const insertionFixture = 'pptx-07-tables-and-charts.pptx';
const appearanceFixture = 'pptx-98-native-chart-series-sources.pptx';
const paper = page => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const target = (page, id) => paper(page) + ` .slide-shape[data-slide-shape="${id}"]`;
const ribbon = (label, tag = '') => `.document-ribbon:not([hidden]) ${tag}[aria-label="${label}"]:not(:disabled)`;
export const pptxNativeChartEditingFixtures = [insertionFixture, 'regressions/' + appearanceFixture];

export async function checkPptxNativeChartEditingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const edit = async () => {
    const action = '.document-mode[aria-label="编辑"]';
    if (await evaluate(`Boolean(${ui(action)})`)) await hit('enter presentation editor', action);
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`),
      'finish opening native chart editing');
  };
  const tab = label => hit(label, `[role=tab][aria-label="${label}"]`);
  const openSlide = async page => {
    const navigation = `.office-nav [data-slide-number="${page}"]`;
    await hit(`select slide ${page}`, navigation);
    await until(() => evaluate(`Boolean(${ui(navigation + '[aria-current="page"]')} && ${ui(paper(page))})`),
      `slide ${page} becomes active in the editor`);
  };
  const model = async page => {
    const id = await activeDocument();
    const deck = (await host.runtime.dispatch('document.preview', { id, view: 'workbench' })).content.presentation;
    const slide = deck.slides[page - 1];
    return { id, slide, chart: slide.elements.findLast(shape => shape.type === 'chart') };
  };
  const readAgent = async page => {
    const { id, slide, chart } = await model(page);
    const result = await host.runtime.dispatch('document.preview', { id, view: 'pptx-agent-ast', selector: {
      scope: 'chart', slideId: slide.id, shapeId: chart.id,
    } });
    return result.content.pptx.chart;
  };
  const choose = async page => {
    await openSlide(page);
    const { chart } = await model(page);
    const selector = target(page, chart.id);
    await until(() => evaluate(`Boolean(${ui(selector)}?.querySelector('.office-chart'))`), 'the active chart has an editable shape');
    await evaluate(`${ui(selector)}.scrollIntoView({ block: 'nearest', inline: 'nearest' })`);
    await mouseClick(selector);
    await until(() => evaluate(`Boolean(${ui(selector + '.office-active-object')})`), 'the requested chart is active');
    await tab('图表工具');
    return selector;
  };
  const raster = selector => evaluate(`${ui(selector + ' .office-chart')}?.toDataURL()`);
  const matchCanvas = (selector, predicate, witness) => until(async () => {
    const image = await raster(selector);
    return image && image.length > 12000 && predicate(image) ? image : undefined;
  }, witness);
  const form = async (label, fields) => {
    const selector = '.form-popover form';
    const target = ribbon(label, 'button');
    await until(() => evaluate(`Boolean(${ui(target)})`), label);
    if (await evaluate(`${ui(target)}.closest('[data-office-group]')?.dataset.officeGroup === 'compact'`)) {
      await evaluate(`${ui(target)}.closest('[data-office-group]').querySelector('.office-group-trigger').click()`);
      await hit(label, '.office-group-popup button[aria-label="' + label + '"]');
    } else await hit(label, target);
    for (const [field, value] of Object.entries(fields)) {
      const input = `${selector} [aria-label="${field}"]`;
      const kind = await until(() => evaluate(`${ui(input)}?.tagName`), `chart setting ${field}`);
      if (kind === 'SELECT') await valueOf(input, value);
      else {
        await evaluate(`${ui(input)}.focus(); ${ui(input)}.select()`);
        await call('Input.insertText', { text: value });
      }
    }
    await evaluate(`${ui(selector)}.requestSubmit()`);
    await waitForForm();
  };
  const select = (label, value) => valueOf(ribbon(label, 'select'), value);
  const path = name => join(project, name);
  const preserve = (name, tag) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(path(name), join(savedChecklistSamples, `${tag}-desktop-reopened.pptx`));
  };
  const differ = (before, after) => [...new Set([...Object.keys(before), ...Object.keys(after)])].filter(part =>
    !before[part] || !after[part] || Buffer.compare(before[part], after[part]) !== 0).sort();
  const reopen = async (name, page) => {
    await reopenSavedOffice(name, paper(1));
    await edit();
    await openSlide(page);
  };

  await resize(1660, 1020);
  const original = unzipSync(readFileSync(path(insertionFixture)));
  await openOffice(insertionFixture, paper(1));
  await edit();
  await tab('插入');
  await form('图表', {
    '类型': 'bar', '标题': 'Warehouse fit checks', '系列名称': 'Minutes',
    '类目（逗号分隔）': 'Bay A,Bay B,Bay C', '数值（逗号分隔）': '32,27,41',
  });
  await until(async () => (await model(1)).chart?.title === 'Warehouse fit checks', 'the inserted chart is live before save');
  const { chart: inserted } = await model(1);
  const insertedTarget = await choose(1);
  const initial = await matchCanvas(insertedTarget, () => true, 'the new embedded chart paints before save');
  assert.deepEqual((await readAgent(1)).series.points.items.map(point => point.value), [32, 27, 41]);
  await form('编辑图表数据', { '系列 1 · 数值 · 1': '37' });
  await until(async () => (await readAgent(1)).series.points.items[0].value === 37, 'the current AST exposes the unsaved workbook edit');
  const fitted = await matchCanvas(insertedTarget, image => image !== initial, 'the changed embedded chart data repaints');
  await shot('checklist-pptx-07-e237-live');
  await saveDocument();
  const insertedEntries = unzipSync(readFileSync(path(insertionFixture)));
  const parts = differ(original, insertedEntries);
  assert.deepEqual(parts.filter(part => original[part]), ['[Content_Types].xml', 'ppt/slides/_rels/slide1.xml.rels', 'ppt/slides/slide1.xml']);
  const workbook = unzipSync(insertedEntries[inserted.sourceWorkbook.partPath]);
  assert.match(strFromU8(workbook['xl/worksheets/sheet1.xml']), /<v>37<\/v>/u);
  assert.ok(insertedEntries[inserted.partPath]);
  await reopen(insertionFixture, 1);
  assert.equal((await model(1)).chart.sourceWorkbook.partPath, inserted.sourceWorkbook.partPath);
  assert.deepEqual((await readAgent(1)).series.points.items.map(point => point.value), [37, 27, 41]);
  await matchCanvas(insertedTarget, image => image === fitted, 'the new native chart repaints identically on cold reopen');
  await shot('checklist-pptx-07-e237-reopened');
  preserve(insertionFixture, 'pptx-07-e237');
  passed('PPTX-E237');

  await toggleMax(false);
  await openOffice(appearanceFixture, paper(1));
  await edit();
  async function observe(page, name, change, check) {
    const selector = await choose(page);
    const baseline = unzipSync(readFileSync(path(appearanceFixture)));
    const old = await matchCanvas(selector, () => true, 'the original chart paints');
    const { chart } = await model(page);
    await change();
    await until(async () => check((await model(page)).chart), `${name} updates the live chart AST`);
    const rendered = await matchCanvas(selector, image => image !== old, `${name} changes the actual chart canvas`);
    await shot(`checklist-pptx-98-${name}-live`);
    await saveDocument();
    const saved = unzipSync(readFileSync(path(appearanceFixture)));
    assert.deepEqual(differ(baseline, saved), [chart.partPath], 'only the selected native chart part was written');
    assert.deepEqual(saved[chart.sourceWorkbook.partPath], baseline[chart.sourceWorkbook.partPath]);
    await reopen(appearanceFixture, page);
    assert.ok(check((await model(page)).chart), `${name} survives a new document session`);
    await matchCanvas(selector, image => image === rendered, `${name} paints identically after cold reopen`);
    await shot(`checklist-pptx-98-${name}-reopened`);
    preserve(appearanceFixture, `pptx-98-${name}`);
    return strFromU8(saved[chart.partPath]);
  }
  await observe(2, 'e238', () => select('图表类型', 'line'), chart => chart.chartType === 'line' && chart.chartAppearance.plot === 'line');
  assert.equal((await readAgent(2)).type, 'line');
  passed('PPTX-E238');
  await observe(2, 'e238-restore', () => select('图表类型', 'bar'), chart => chart.chartType === 'bar');
  await observe(2, 'e240', () => select('图表布局', 'compact'), chart => chart.chartAppearance.layout?.width === .65);
  passed('PPTX-E240');
  await observe(2, 'e241', () => select('图表预设样式', '26'), chart => chart.chartAppearance.style === 26);
  passed('PPTX-E241');
  await observe(2, 'e242', () => form('分类轴标题', { '标题内容': 'Inspection batch' }), chart =>
    chart.chartAppearance.axisTitles.category === 'Inspection batch' && chart.chartAppearance.axisTitles.value === 'Pressure (kPa)');
  passed('PPTX-E242');
  await observe(2, 'e243-remove', () => select('图例', 'none'), chart => !chart.chartAppearance.legend);
  await observe(3, 'e243-insert', () => select('图例', 'r'), chart => chart.chartAppearance.legend?.position === 'r');
  passed('PPTX-E243');
  await observe(2, 'e244-point', () => form('编辑单点标签', { '数据点': '0:2', '标签内容': 'Witness check' }),
    chart => chart.chartAppearance.series[0].points[0]?.text === 'Witness check');
  await observe(2, 'e244-plot', () => form('编辑数据标签', {
    '标签位置': 'outEnd', '显示数值': 'yes', '显示系列名称': 'yes', '显示类别名称': 'no', '分隔方式': 'newline',
  }), chart => chart.chartAppearance.labels?.showSeries && chart.chartAppearance.labels.separator === '\n'
    && chart.chartAppearance.series[0].points[0]?.text === 'Witness check');
  const labels = await readAgent(2);
  assert.deepEqual(labels.series.labels, {});
  assert.equal(labels.series.pointLabels.items[0].index, 2);
  assert.equal(labels.series.pointLabels.items[0].text, 'Witness check');
  passed('PPTX-E244');
  if (await evaluate("document.querySelectorAll('.dock').length === 1")) {
    await toggleMax(false);
    await until(() => evaluate("document.querySelectorAll('.dock').length > 1"), 'restore the project tree after chart edits');
  }
}
