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

const fixture = 'pptx-98-native-chart-series-sources.pptx';
const source = 'regressions/' + fixture;
const paper = page => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const target = page => paper(page) + ' .slide-shape[data-slide-shape]:has(.office-chart)';
const canvas = page => paper(page) + ' .office-chart';
const action = label => `.document-ribbon:not([hidden]) button[aria-label="${label}"]:not(:disabled)`;
export const pptxNativeChartAppearanceFixtures = [source];

export async function checkPptxNativeChartAppearanceDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf, waitForForm } = context;
  const file = join(project, fixture);
  let prior = readFileSync(file);
  const edit = () => hit('enter presentation editor', '.document-mode[aria-label="编辑"]');
  const openSlide = async page => {
    const navigation = `.office-nav [data-slide-number="${page}"]`;
    await hit(`select slide ${page}`, navigation);
    await until(() => evaluate(`Boolean(${ui(navigation + '[aria-current="page"]')} && ${ui(paper(page))})`),
      `slide ${page} becomes active in the editor`);
  };
  const choose = async page => {
    await openSlide(page);
    await until(() => evaluate(`Boolean(${ui(target(page))})`), 'the active chart has an editable shape');
    await evaluate(`${ui(target(page))}.scrollIntoView({ block: 'nearest', inline: 'nearest' })`);
    await mouseClick(target(page));
    await until(() => evaluate(`Boolean(${ui(target(page) + '.office-active-object')})`), 'the chart is the active object');
    await hit('open Chart Tools ribbon', '[role=tab][aria-label="图表工具"]');
  };
  const model = async page => {
    const id = await activeDocument();
    const deck = (await host.runtime.dispatch('document.preview', { id })).content.presentation;
    const slide = deck.slides[page - 1];
    return { id, slide, chart: slide.elements.find(shape => shape.type === 'chart') };
  };
  const readAgent = async (page, seriesIndex = 0) => {
    const { id, slide, chart } = await model(page);
    const result = await host.runtime.dispatch('document.preview', { id, view: 'pptx-agent-ast',
      selector: { scope: 'chart', slideId: slide.id, shapeId: chart.id, seriesIndex, limit: 1 } });
    return result.content.pptx.chart;
  };
  const raster = page => evaluate(`${ui(canvas(page))}?.toDataURL()`);
  const matchCanvas = (page, before, witness) => until(async () => {
    const image = await raster(page);
    return image && image !== before && image.length > 12000 ? image : undefined;
  }, witness);
  const form = async (label, fields) => {
    const selector = '.form-popover form';
    const group = await evaluate(`${ui(action(label))}?.closest('[data-office-group]')?.dataset.officeGroup`);
    if (group === 'compact') {
      await evaluate(`${ui(action(label))}.closest('[data-office-group]').querySelector('.office-group-trigger').click()`);
      await hit(label, '.office-group-popup button[aria-label="' + label + '"]:not(:disabled)');
    } else await hit(label, action(label));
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
  const save = async (page, tag) => {
    const { chart } = await model(page);
    await saveDocument();
    const written = readFileSync(file);
    const original = unzipSync(prior), updated = unzipSync(written);
    assert.deepEqual(Object.keys(original).sort(), Object.keys(updated).sort());
    assert.deepEqual(Object.keys(original).filter(part => Buffer.compare(original[part], updated[part]) !== 0),
      [chart.partPath], 'only the selected native chart part was written');
    assert.deepEqual(updated[chart.sourceWorkbook.partPath], original[chart.sourceWorkbook.partPath]);
    prior = written;
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      copyFileSync(file, join(savedChecklistSamples, `pptx-98-${tag}-desktop-reopened.pptx`));
    }
    return strFromU8(updated[chart.partPath]);
  };
  const observe = async (page, name, change, check) => {
    await choose(page);
    const before = await matchCanvas(page, undefined, 'the chart paints its original data');
    await change();
    await until(async () => check(await model(page)), `${name} updates the live native chart`);
    const rendered = await matchCanvas(page, before, `${name} changes the actual chart canvas`);
    await shot(`checklist-pptx-98-${name}-live`);
    const xml = await save(page, name);
    await reopenSavedOffice(fixture, paper(1));
    await edit();
    await openSlide(page);
    await until(async () => check(await model(page)), `${name} survives a fresh document session`);
    assert.equal(await matchCanvas(page, undefined, `${name} paints on the cold-opened chart`), rendered);
    await shot(`checklist-pptx-98-${name}-reopened`);
    return xml;
  };

  await resize(1660, 1020);
  await openOffice(fixture, paper(1));
  await edit();
  await choose(3);
  const baseline = (await model(3)).chart.series[0];
  await form('新增数据系列', {
    '名称单元格（含工作表名）': baseline.nameFormula, '数值区域（含工作表名）': baseline.valueFormula,
  });
  await until(async () => (await model(3)).chart.series.length === 2, 'two independently addressable line series');
  await save(3, 'marker-line-pair-baseline');
  const markerXml = await observe(3, 'marker', () => form('系列标记', {
    '系列': '1', '标记形状': 'triangle', '标记尺寸（磅）': '9',
  }), ({ chart }) => chart.chartAppearance.series[0]?.marker?.symbol === 'circle'
    && chart.chartAppearance.series[1]?.marker?.symbol === 'triangle' && chart.chartAppearance.series[1].marker.size === 9);
  assert.match(markerXml, /<c:symbol val="triangle"\s*\/><c:size val="9"/u);
  const selectedMarker = await readAgent(3, 1);
  assert.deepEqual(selectedMarker.series.marker, { symbol: 'triangle', size: 9 });
  assert.deepEqual((await readAgent(3)).series.marker, { symbol: 'circle', size: 5 });
  passed('PPTX-E265');

  const axisId = (await model(3)).chart.chartAppearance.valueAxisId;
  const logXml = await observe(3, 'log-axis',
    () => valueOf('.document-ribbon select[aria-label="数值轴刻度"]:not(:disabled)', '10'),
    ({ chart }) => chart.chartAppearance.valueAxisId === axisId && chart.chartAppearance.scale.logBase === 10
      && chart.axes.find(axis => axis.type === 'category').logBase === undefined);
  assert.match(logXml, /<c:valAx>.*?<c:scaling><c:logBase val="10"/su);
  assert.deepEqual((await readAgent(3)).appearance.scale, { min: 1, max: 1000, minorStep: 50, logBase: 10 });
  passed('PPTX-E266');

  for (const [page, visible, interval] of [[2, true, 5], [3, false, 50]]) {
    const tag = visible ? 'minor-grid-visible' : 'minor-grid-removed';
    const xml = await observe(page, tag, () => hit('toggle minor gridlines on the value axis', action('辅助网格线')),
      ({ chart }) => Boolean(chart.chartAppearance.minorGridlines) === visible && chart.chartAppearance.scale.minorStep === interval);
    assert.equal(/<c:minorGridlines[\s>]/u.test(xml), visible);
    assert.match(xml, new RegExp(`<c:minorUnit val="${interval}"`, 'u'));
  }
  passed('PPTX-E267');

  const tableXml = await observe(2, 'data-table', () => form('图表数据表', {
    '显示数据表': 'yes', '水平边框': 'yes', '垂直边框': 'no', '外边框': 'yes', '图例键': 'no',
  }), ({ chart }) => Boolean(chart.chartAppearance.dataTable?.horizontal && chart.chartAppearance.dataTable.outline
    && !chart.chartAppearance.dataTable.vertical && !chart.chartAppearance.dataTable.keys));
  assert.match(tableXml, /<c:dTable><c:showHorzBorder val="1"\s*\/><c:showVertBorder val="0"/u);
  assert.deepEqual((await readAgent(2)).appearance.dataTable, { horizontal: true, vertical: false, outline: true, keys: false });
  passed('PPTX-E268');
}
