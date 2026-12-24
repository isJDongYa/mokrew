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
import { authoredEquation, calculatedEquation, chartReference, specializedChartFixture, specializedTitle,
  verifySpecializedChartArchive } from './check-xlsx-specialized-charts.mjs';

export const specializedChartFixtures = [specializedChartFixture];

export async function checkXlsxSpecializedCharts({ openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit,
  resize, toggleMax, valueOf, waitForForm, gridValue, pressEnter, project, savedChecklistSamples, passed }) {
  const native = join(project, specializedChartFixture);
  const grid = '.worksheet-grid';
  const titleSelector = title => '.worksheet-drawing canvas[aria-label=' + JSON.stringify(title) + ']';
  const objectSelector = title => '.worksheet-drawing[aria-label=' + JSON.stringify(title) + ']';
  const ribbon = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const form = label => '.form-popover [aria-label=' + JSON.stringify(label) + ']';
  const insert = '.document-ribbon [role=tab][aria-label="插入"]';
  const submit = '.form-popover button[type=submit]';
  const blue = '66,121,181';
  const trend = 'Linear measurements', existing = 'Verified author equation', date = 'Irregular posting dates',
    converted = 'Retained conversion series';
  async function show(sheet) { await gridValue(sheet, 'A1') }
  async function select(ref) {
    await pressEnter('.worksheet-formula > input:first-child', ref);
    await until(() => evaluate('Boolean(' + ui(grid + ' td[data-cell=' + JSON.stringify(ref) + '].worksheet-active-cell') + ')'),
      'select worksheet anchor ' + ref);
  }
  async function begin(label) {
    await hit('perform native chart command ' + label, ribbon(label));
    await until(() => evaluate('Boolean(' + ui(submit) + ')'), 'mount the native chart form');
  }
  async function apply(values) {
    for (const [label, value] of Object.entries(values)) await valueOf(form(label), value);
    await hit('write the native chart command', submit);
    await waitForForm();
  }
  async function format(title, action) {
    await hit('select the native drawing ' + title, objectSelector(title));
    await hit('open Chart Format', '.document-ribbon [role=tab][data-office-tab="drawing"]');
    await begin(action);
  }
  async function painted(title) {
    const selector = ui(titleSelector(title));
    await until(() => evaluate(selector + '?.getBoundingClientRect().width >= 285'), 'paint chart ' + title);
    return evaluate(`(() => {
      const plot = ${selector}, width = plot.width, height = plot.height;
      const data = plot.getContext('2d').getImageData(0, 0, width, height).data;
      const pixel = (x,y) => [...data.subarray((y*width+x)*4,(y*width+x)*4+3)].join(',');
      const colors = [0,0,0,0];
      for (let y = 40; y < height - 42; y++) for (let x = 42; x < width - 17; x++) {
        const offset = (y*width+x)*4;
        const r=data[offset], g=data[offset+1], b=data[offset+2];
        if (r===66 && g===121 && b===181) colors[0]++;
        else if (r===210 && g===118 && b===69) colors[1]++;
        else if (r>=130 && r<=143 && g>=75 && g<=91 && b>=96 && b<=108) colors[2]++;
        else if (r>=97 && r<=110 && g>=51 && g<=62 && b>=57 && b<=74 && x>320 && y<=62) colors[3]++;
      }
      const points = {
        radar:[[320,144],[404,172],[320,228],[208,172]],
        stock:[[78,220],[158,180],[479,150],[591,170],[595,103]],
        dates:[[268,91],[193,91],[407,159],[455,159]],
      };
      return { colors, categoryAxis:plot.dataset.categoryAxis, description:plot.getAttribute('aria-description'),
        points:Object.fromEntries(Object.entries(points).map(([kind,points])=>[kind,points.map(([x,y])=>pixel(x,y))])) };
    })()`);
  }
  const capture = name => shot('xlsx-84-' + name);
  async function verifyGeometry(mode, suffix) {
    const pixels = await painted(specializedTitle[mode]);
    if (mode === 'radar') assert.deepEqual(pixels.points.radar, Array(4).fill(blue));
    if (mode === 'stock') assert.ok(pixels.points.stock.filter(point => point === blue).length >= 4, JSON.stringify(pixels));
    if (mode === 'combo') {
      assert.ok(pixels.colors[0] > 9000 && pixels.colors[1] > 200 && pixels.colors[1] < 3200, JSON.stringify(pixels));
      assert.equal(pixels.description, 'Actual · Forecast');
    }
    await capture(mode + '-' + suffix);
  }
  async function verifyDateAxis(mode, suffix) {
    const chart = await painted(date);
    assert.equal(chart.categoryAxis, mode);
    const offsets = mode === 'date' ? [1,3] : [0,2];
    for (const index of offsets) assert.equal(chart.points.dates[index], blue, JSON.stringify(chart));
    await capture('axis-' + mode + '-' + suffix);
  }
  async function verifyEquation(title, label, suffix) {
    const pixels = await painted(title);
    assert.equal(pixels.description, label);
    assert.ok(pixels.colors[2] > 120, 'actual dashed trendline pixels ' + JSON.stringify(pixels));
    assert.ok(pixels.colors[3] > 20, 'actual equation glyph pixels ' + JSON.stringify(pixels));
    await capture(suffix);
  }

  await resize(1700, 1040);
  await openOffice(specializedChartFixture, grid);
  const original = readFileSync(native);
  await show('Authored equations');
  await verifyEquation(existing, authoredEquation, 'authored-equation-original');
  await hit('open the native editing ribbon', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'mount the worksheet editor');

  const creation = [
    ['radar', 'Radar case', '插入图表', { 图表类型: 'radar', 类别区域: chartReference('Radar case','A'), 数值区域: chartReference('Radar case','B') }],
    ['stock', 'Stock case', '股价图', { 日期区域: chartReference('Stock case','A'), 最高价区域: chartReference('Stock case','B'),
      最低价区域: chartReference('Stock case','C'), 收盘价区域: chartReference('Stock case','D') }],
    ['combo', 'Combo case', '组合图', { 类别区域: chartReference('Combo case','A'), 柱形数值区域: chartReference('Combo case','B'),
      折线数值区域: chartReference('Combo case','C'), 柱形系列: 'Actual', 折线系列: 'Forecast' }],
  ];
  for (const [mode, sheet, label, values] of creation) {
    await show(sheet);
    await select('E3');
    await hit('open Insert tools for ' + mode, insert);
    await begin(label);
    await apply({ 标题: specializedTitle[mode], ...values });
    await verifyGeometry(mode, 'created');
  }

  await show('Type convert');
  assert.ok((await painted(converted)).colors[0] > 9000);
  await format(converted, '更改图表类型');
  await apply({ 图表类型: 'line' });
  const line = await painted(converted);
  assert.ok(line.colors[0] > 300 && line.colors[0] < 2500 && line.categoryAxis === 'category', JSON.stringify(line));
  await capture('converted-column-to-line');

  await show('Date-axis case');
  await verifyDateAxis('category', 'original');
  await format(date, '类别轴类型');
  await apply({ 轴类型: 'date' });
  await verifyDateAxis('date', 'changed');
  await format(date, '类别轴类型');
  await apply({ 轴类型: 'category' });
  await verifyDateAxis('category', 'restored');
  await format(date, '类别轴类型');
  await apply({ 轴类型: 'date' });

  await show('Trendline case');
  assert.equal((await painted(trend)).colors[2], 0);
  await format(trend, '线性趋势线');
  await apply({ 显示公式: 'no' });
  const fitted = await painted(trend);
  assert.equal(fitted.description, null);
  assert.ok(fitted.colors[2] > 120, JSON.stringify(fitted));
  await capture('native-trendline-without-label');
  await format(trend, '线性趋势线');
  await apply({ 显示公式: 'yes' });
  await verifyEquation(trend, calculatedEquation, 'generated-equation');
  await saveDocument();
  verifySpecializedChartArchive(original, readFileSync(native));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(native, join(savedChecklistSamples, specializedChartFixture));
  }
  await reopenSavedOffice(specializedChartFixture, grid);
  for (const [mode, sheet] of creation) {
    await show(sheet);
    await verifyGeometry(mode, 'reopened');
  }
  await show('Type convert');
  assert.ok((await painted(converted)).colors[0] < 2500);
  await capture('converted-reopened');
  await show('Date-axis case');
  await verifyDateAxis('date', 'reopened');
  await show('Trendline case');
  await verifyEquation(trend, calculatedEquation, 'generated-equation-reopened');
  await show('Authored equations');
  await verifyEquation(existing, authoredEquation, 'authored-equation-reopened');
  await toggleMax(false);
  await resize(1280, 900);
  passed('XLSX-E251', 'XLSX-E252', 'XLSX-E253', 'XLSX-E254', 'XLSX-E260', 'XLSX-E264', 'XLSX-E265', 'XLSX-R059', 'XLSX-R060');
}
