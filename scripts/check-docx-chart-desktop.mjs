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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const chartFixtures = ['docx-45-pressure-trends-during-drawdown.docx'];

export async function checkDocxPaperChartParts({ call, evaluate, resize, openOffice, mouseClick, until, saveDocument, reopenSavedOffice,
  activeDocument, host, shot, project, savedChecklistSamples, passed, ui }) {
  const [name] = chartFixtures;
  const file = join(project, name);
  const chart = '.office-page [data-word-chart="11"]';
  const frame = '.office-page .word-chart:has(img[alt="Valve pressure by batch"])';
  const marking = chart + ' .word-chart-part-outline:not([hidden])';
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const chartPart = 'word/charts/inspection-pressure.xml';
  const archive = () => unzipSync(readFileSync(file));
  const original = archive();
  const changes = [];
  await resize(1600, 960);
  await openOffice(name, frame);
  if (await evaluate('Boolean(' + ui('button.document-mode[aria-label="编辑"]') + ')')) await mouseClick('button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(chart) + ')'), 'the actual editable native chart is visible');
  await evaluate(ui(chart) + '.scrollIntoView({ block:"center", inline:"nearest" })');
  const area = async () => evaluate(`(() => {
    const rect = ${ui(frame)}.getBoundingClientRect();
    const scale = Math.min(rect.width / 640, rect.height / 320);
    return { left: rect.left, top: rect.top, width: rect.width, height: rect.height,
      dx: (rect.width - 640 * scale) / 2, dy: (rect.height - 320 * scale) / 2, scale };
  })()`);
  const point = async (x, y) => {
    const box = await area();
    return { x: box.left + box.dx + x * box.scale, y: box.top + box.dy + y * box.scale };
  };
  const pointer = (type, at, buttons) => call('Input.dispatchMouseEvent', { type, ...at, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left',
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const click = async (x, y) => {
    const at = await point(x, y);
    await pointer('mousePressed', at, 1);
    await pointer('mouseReleased', at, 0);
  };
  const escape = async () => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  };
  const part = () => evaluate(ui(marking) + '?.dataset.wordChartPart');
  const expectPart = async (expected) => until(async () => {
    const actual = await part();
    return (expected instanceof RegExp ? expected.test(actual ?? '') : actual === expected);
  }, 'the chart selects ' + (expected ?? 'its whole chart area'));
  const dataPoint = await evaluate(`(() => {
    const image = ${ui(chart + ' img')};
    const canvas = document.createElement('canvas');
    canvas.width = 640; canvas.height = 320;
    const paint = canvas.getContext('2d');
    paint.drawImage(image, 0, 0, 640, 320);
    const pixels = paint.getImageData(0, 0, 640, 320).data;
    const samples = [];
    for (let y = 53; y < 240; y++) for (let x = 64; x < 400; x++) {
      const i = (640 * y + x) * 4;
      if (pixels[i] === 66 && pixels[i + 1] === 121 && pixels[i + 2] === 181) samples.push({ x, y });
    }
    return samples[Math.floor(samples.length * .6)];
  })()`);
  assert.ok(dataPoint);
  const initial = await state();
  await click(10, 12);
  await until(() => evaluate('Boolean(' + ui(chart + '[data-selected]') + ')'), 'the chart area appears on first click');
  await expectPart(undefined);
  for (const [expected, label] of [['plot', 'plot'], ['series:0', 'series'], [/^point:0:/u, 'point']]) {
    await click(dataPoint.x, dataPoint.y);
    await expectPart(expected);
    changes.push(await part());
    await shot('docx-chart-select-' + label);
  }
  for (const expected of ['series:0', 'plot', undefined]) {
    await escape();
    await expectPart(expected);
  }
  for (const [x, y, expected] of [[320, 16, 'title'], [40, 140, 'axis:value'], [245, 271, 'axis:category'], [80, 307, 'legend']]) {
    await click(x, y);
    await expectPart(expected);
    changes.push(expected);
  }
  assert.equal((await state()).cursor, initial.cursor);
  const before = await area();
  const legend = await point(80, 307);
  const target = await point(28, 160);
  const drag = async cancel => {
    await pointer('mousePressed', legend, 1);
    await pointer('mouseMoved', target, 1);
    await until(() => evaluate('Boolean(' + ui(marking + '[data-word-chart-drag]') + ')'), 'the legend has a separate drag outline');
    assert.deepEqual(await area(), before);
    if (cancel) {
      await escape();
      await until(() => evaluate('!' + ui(marking + '[data-word-chart-drag]')), 'Escape restores the original legend outline');
    }
    await pointer('mouseReleased', target, 0);
  };
  await drag(true);
  assert.equal((await state()).cursor, initial.cursor);
  await expectPart('legend');
  await drag(false);
  const paperChart = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word
    .blocks.flatMap(item => item.runs ?? []).find(run => String(run.image?.drawingId) === '11').image.chart;
  const hasLegend = position => until(async () => (await paperChart()).legend.position === position, 'the native legend position is ' + position);
  await hasLegend('left');
  assert.equal((await state()).cursor, initial.cursor + 1);
  const history = async label => {
    const button = '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
    await until(() => evaluate('Boolean(' + ui(button) + ')'), 'native chart history is ready');
    await mouseClick(button);
  };
  await history('撤销');
  await hasLegend('bottom');
  await history('重做');
  await hasLegend('left');
  await saveDocument();
  const saved = archive();
  assert.match(Buffer.from(saved[chartPart]).toString(), /<c:legendPos val="l"/u);
  const drawing = bytes => Buffer.from(bytes['word/document.xml']).toString().match(/<w:drawing[ >][\s\S]*?<\/w:drawing>/u)?.[0];
  assert.equal(drawing(saved), drawing(original));
  assert.deepEqual(saved['word/embeddings/Microsoft_Excel_Sheet1.xlsx'], original['word/embeddings/Microsoft_Excel_Sheet1.xlsx']);
  assert.deepEqual(saved['word/_rels/document.xml.rels'], original['word/_rels/document.xml.rels']);
  await reopenSavedOffice(name, frame);
  await hasLegend('left');
  const reopened = await area();
  assert.equal(reopened.width, before.width);
  assert.equal(reopened.height, before.height);
  await shot('docx-chart-legend-reopened');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, name));
    writeFileSync(join(savedChecklistSamples, 'paper-chart-parts.json'), JSON.stringify({ name, dataPoint, changes, before, reopened, legend, target }, null, 2));
  }
  passed('DOCX-088-chart-parts-and-native-legend-drag');
}

export async function checkDocxChart({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, mouseClick, valueOf, toggleMax, resize, project, savedChecklistSamples, ui, waitForForm }) {
  const [name] = chartFixtures;
  const paper = '.document-body .office-page';
  const images = paper + ' .word-chart > img';
  const drawing = paper + ' [data-word-chart="11"]';
  const design = '[role=tab][aria-label="图表设计"]';
  const initial = 'Valve pressure by batch';
  const title = 'Pressure verification';
  const typeSelect = 'select[aria-label="类型"]';
  const measured = 'button[aria-label="Measured"]';
  const selector = label => images + '[alt=' + JSON.stringify(label) + ']';
  const form = '.form-popover form';
  const controls = { title: '标题', type: '类型', name: '系列名称', data: '每行填写一组分类与数值，用制表符分隔',
    range: '工作表区域', values: '数据值（每行一个）' };
  const control = id => form + ' [aria-label=' + JSON.stringify(controls[id]) + ']';
  const savedPath = join(project, name);
  const chartPart = 'word/charts/inspection-pressure.xml';
  const workbookPart = 'word/embeddings/Microsoft_Excel_Sheet1.xlsx';
  const initialParts = unzipSync(readFileSync(savedPath));

  async function painted(label) {
    await until(() => evaluate(`(() => {
      const img = ${ui(selector(label))};
      if (!img?.complete || img.naturalWidth < 320 || img.getBoundingClientRect().width < 100) return false;
      const canvas = document.createElement('canvas');
      canvas.width = img.naturalWidth; canvas.height = img.naturalHeight;
      const context = canvas.getContext('2d');
      context.drawImage(img, 0, 0);
      const data = context.getImageData(0, 0, canvas.width, canvas.height).data;
      for (let i = 0; i < data.length; i += 4) {
        if (data[i] === 66 && data[i + 1] === 121 && data[i + 2] === 181 && data[i + 3] === 255) return true;
      }
      return false;
    })()`), 'paint the actual data series in ' + label);
    return evaluate(ui(selector(label)) + '.getAttribute("src")');
  }

  async function openForm(button, fields) {
    await hit('open Word chart form ' + button, button);
    await until(() => evaluate('Boolean(' + ui(form) + ')'), 'show the Word chart form');
    for (const [id, expected] of Object.entries(fields)) {
      assert.equal(await evaluate(ui(control(id)) + '?.value'), expected);
    }
  }
  async function applyForm(changes) {
    for (const [id, value] of Object.entries(changes)) await valueOf(control(id), value);
    await click(form + ' button[type=submit]');
    await waitForForm();
  }
  async function selectChart() {
    await until(() => evaluate(`(() => {
      const figure = ${ui(drawing)}; if (!figure) return false;
      figure.scrollIntoView({ block: 'center' });
      return figure.getBoundingClientRect().width > 0;
    })()`), 'bring the native Word chart into view');
    await mouseClick(drawing + ' img');
    await hit('show contextual chart design ribbon', design);
  }

  await resize(1600, 1000);
  await openOffice(name, paper);
  const originalImage = await painted(initial);
  await shot('docx-45-pressure-columns-cache');
  await hit('edit the original Word chart', 'button.document-mode[aria-label="编辑"]');
  await selectChart();
  const sourceButton = '[role=group][aria-label="数据来源"] ' + measured;
  const valuesButton = '[role=group][aria-label="编辑数据"] ' + measured;
  await openForm(sourceButton, { range: "'Review Data'!$B$2:$B$4" });
  await applyForm({ range: "'Review Data'!$D$2:$D$4" });
  const retargeted = await painted(initial);
  assert.notEqual(retargeted, originalImage);
  await openForm(valuesButton, { values: '46\n47\n58' });
  await applyForm({ values: '49\n55\n61' });
  const newValues = await painted(initial);
  assert.notEqual(newValues, retargeted);
  await openForm('button[aria-label="图表标题"]', { title: initial });
  await applyForm({ title });
  const retitled = await painted(title);
  await hit('open chart type chooser', 'button[aria-label="更改图表类型"]:not(:disabled)');
  await hit('convert the same source chart to a line chart', '[role=menuitem][aria-label="折线图"]');
  await until(async () => (await painted(title)) !== retitled, 'paint the changed plot type');

  await hit('open Word insert ribbon', '[role=tab][aria-label="插入"]');
  await openForm('button[aria-label="插入图表"]:not(:disabled)', { type: 'bar' });
  assert.deepEqual(await evaluate('[...' + ui(form + ' ' + typeSelect) + '.options].map(option => option.value)'), ['bar', 'line', 'pie']);
  await applyForm({ title: 'Valve staging', type: 'pie', name: 'Stage totals', data: 'Pump\t12\nReturn\t7\nReserve\t5' });
  await painted('Valve staging');
  await shot('docx-45-charts-native-ast-before-save');
  await saveDocument();
  const savedParts = unzipSync(readFileSync(savedPath));
  const series = Buffer.from(savedParts[chartPart]).toString();
  const word = Buffer.from(savedParts['word/document.xml']).toString();
  assert.match(series, /<c:lineChart[> ]/u);
  assert.match(series, /<a:t>Pressure verification<\/a:t>/u);
  assert.match(series, /<c:f>'Review Data'!\$D\$2:\$D\$4<\/c:f>/u);
  for (const value of [49, 55, 61]) assert.ok(series.includes('<c:v>' + value + '</c:v>'));
  assert.equal((word.match(/<wp:inline(?=[> ])/gu) ?? []).length, 2);
  const [createdPart] = Object.keys(savedParts).filter(path => /^word\/charts\/[^/]+\.xml$/u.test(path) && path !== chartPart);
  assert.ok(createdPart && Buffer.from(savedParts[createdPart]).toString().includes('<c:pieChart'));
  const createdWorkbook = Object.keys(savedParts).find(path => path !== workbookPart && path.endsWith('.xlsx'));
  assert.ok(createdWorkbook);
  const workbook = unzipSync(savedParts[workbookPart]);
  const sheet = Buffer.from(workbook['xl/worksheets/sheet1.xml']).toString();
  for (const [id, expected] of [['D2', 49], ['D3', 55], ['D4', 61], ['B2', 42]]) {
    assert.match(sheet, new RegExp('<c(?=[^>]* r="' + id + '")[^>]*><v>' + expected + '</v>'));
  }
  assert.deepEqual(savedParts['word/charts/_rels/inspection-pressure.xml.rels'],
    initialParts['word/charts/_rels/inspection-pressure.xml.rels']);
  await reopenSavedOffice(name, paper);
  await painted(title);
  await painted('Valve staging');
  await shot('docx-45-pressure-line-and-pie-reopened');
  if (savedChecklistSamples) copyFileSync(savedPath, join(savedChecklistSamples, 'docx-45-native-charts-reopened.docx'));
  passed('DOCX-P254', 'DOCX-P255', 'DOCX-P256', 'DOCX-E185', 'DOCX-E186', 'DOCX-E187', 'DOCX-E188', 'DOCX-E189');
  await toggleMax(false);
  await resize(1280, 900);
}
