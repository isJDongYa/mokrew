import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const chartFixtures = ['docx-45-pressure-trends-during-drawdown.docx'];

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
