import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { assertChartAuthoringArchive, categorySource, chartAuthoringFixture, pivotTitle, revisedSeriesName,
  valueSource, xlsxChartCases } from './check-xlsx-chart-authoring.mjs';

export const chartAuthoringFixtures = [chartAuthoringFixture];

export async function checkXlsxChartAuthoring(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit, click, resize, toggleMax,
    valueOf, waitForForm, gridValue, pressEnter, project, savedChecklistSamples, passed } = context;
  const grid = '.worksheet-grid';
  const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
  const canvas = title => '.worksheet-drawing canvas[aria-label=' + JSON.stringify(title) + ']';
  const chartNode = title => '.worksheet-drawing[aria-label=' + JSON.stringify(title) + ']';
  const insert = '.document-ribbon [role=tab][aria-label="插入"]';
  const ribbon = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const form = label => '.form-popover [aria-label=' + JSON.stringify(label) + ']';
  const native = join(project, chartAuthoringFixture);

  async function select(ref) {
    await pressEnter('.worksheet-formula > input:first-child', ref);
    await until(() => evaluate('Boolean(' + ui(cell(ref) + '.worksheet-active-cell') + ')'), 'select editable chart anchor ' + ref);
  }
  async function switchTo(name) {
    await gridValue(name, 'A1');
  }
  async function chartPixels(title) {
    const selector = ui(canvas(title));
    await until(() => evaluate(selector + '?.getBoundingClientRect().width >= 285'), 'paint ' + title);
    return evaluate(`(() => {
      const plot = ${selector};
      const width = plot.width, height = plot.height;
      const context = plot.getContext('2d'), data = context.getImageData(0, 0, width, height).data;
      const pixel = (x, y) => [...data.subarray((y*width+x)*4,(y*width+x)*4+3)].join(',');
      const palette = ['66,121,181','210,118,69','64,131,112','138,99,161'];
      const colors = [0,0,0,0], horizontal = new Array(width).fill(0), vertical = new Array(height).fill(0);
      let fill = 0;
      for (let y = 40; y < height - 44; y++) for (let x = 40; x < width - 15; x++) {
        const color = pixel(x,y), index = palette.indexOf(color);
        if (index >= 0) colors[index]++;
        if (index === 0) { horizontal[x]++; vertical[y]++; }
        const [r,g,b] = color.split(',').map(Number);
        if (r >= 185 && r <= 192 && g >= 204 && g <= 211 && b >= 226 && b <= 232) fill++;
      }
      const segments = (bins, min) => bins.reduce((count, amount, index) =>
        count + (amount > min && (index === 0 || bins[index - 1] <= min) ? 1 : 0), 0);
      return { colors, fill, columnCount: segments(horizontal,20), barCount: segments(vertical,90),
        heights: [128,268,407,547].map(x => horizontal[x]),
        scatter: [[58,273],[210,121],[261,197],[617,45],[243,161]].map(([x,y]) => pixel(x,y)),
        legend: plot.getAttribute('aria-description'), legendKey: pixel(63,304) };
    })()`);
  }
  function verifyChart(type, pixels, changed = false) {
    const [blue, orange, green, violet] = pixels.colors;
    switch (type) {
      case 'bar':
        assert.equal(pixels.columnCount, 4);
        assert.ok(blue > 9000, JSON.stringify(pixels));
        if (changed) assert.ok(pixels.heights[0] > pixels.heights[2] && pixels.heights[2] > pixels.heights[1]
          && pixels.heights[1] > pixels.heights[3], JSON.stringify(pixels));
        else assert.ok(pixels.heights[3] > pixels.heights[1] && pixels.heights[1] > pixels.heights[2]
          && pixels.heights[2] > pixels.heights[0], JSON.stringify(pixels));
        break;
      case 'horizontalBar':
        assert.equal(pixels.barCount, 4);
        assert.ok(blue > 18000, JSON.stringify(pixels));
        break;
      case 'line':
        assert.ok(blue > 300 && blue < 2500 && pixels.fill < 200, JSON.stringify(pixels));
        break;
      case 'pie':
        assert.ok(blue > 2100 && orange > blue * 2 && green > blue * 1.4 && violet > orange, JSON.stringify(pixels));
        break;
      case 'area':
        assert.ok(blue > 250 && pixels.fill > 20000, JSON.stringify(pixels));
        break;
      case 'scatter':
        assert.deepEqual(pixels.scatter.slice(0, 4), Array(4).fill('66,121,181'));
        assert.notEqual(pixels.scatter[4], '66,121,181');
        break;
      default: assert.fail(type);
    }
  }
  async function openSeries(title) {
    await hit('select the real chart object ' + title, chartNode(title));
    await hit('open Chart Format', '.document-ribbon [role=tab][aria-label="图表格式"]');
    await hit('open the native series data form', ribbon('编辑系列'));
    await until(() => evaluate('Boolean(' + ui(form('系列名称')) + ')'), 'show current chart series property values');
  }

  await resize(1600, 1000);
  await openOffice(chartAuthoringFixture, grid);
  const original = readFileSync(native);
  await hit('open native worksheet edit mode', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'mount the editable worksheet controls');

  for (const [, sheet, type, title] of xlsxChartCases) {
    await switchTo(sheet);
    await select('E3');
    await hit('open the Insert ribbon for ' + sheet, insert);
    await hit('open Insert Chart', ribbon('插入图表'));
    await until(() => evaluate('Boolean(' + ui(form('标题')) + ')'), 'show the chart type and data form');
    await valueOf(form('图表类型'), type);
    await valueOf(form('标题'), title);
    await valueOf(form('类别区域'), categorySource(sheet, type));
    await valueOf(form('数值区域'), valueSource(sheet));
    await valueOf(form('系列名称'), 'Observed shipments');
    if (type === 'bar') await valueOf(form('显示图例'), 'yes');
    await hit('write the native ' + type + ' chart', '.form-popover button[type=submit]');
    await waitForForm();
    verifyChart(type, await chartPixels(title));
    await shot('xlsx-74-created-' + type);
  }
  await switchTo('Column case');
  await openSeries('Shipment columns');
  assert.equal(await evaluate(ui(form('系列名称')) + '.value'), 'Observed shipments');
  await valueOf(form('系列名称'), revisedSeriesName);
  await valueOf(form('类别区域'), categorySource('Revised data'));
  await valueOf(form('数值区域'), valueSource('Revised data'));
  await hit('save the selected source area and native series name', '.form-popover button[type=submit]');
  await waitForForm();
  const edited = await chartPixels('Shipment columns');
  verifyChart('bar', edited, true);
  assert.equal(edited.legend, revisedSeriesName);
  assert.equal(edited.legendKey, '66,121,181');
  await shot('xlsx-74-revised-series-and-name');

  await switchTo('Pivot case');
  await select('B4');
  await hit('open Insert tools for the active PivotTable', insert);
  await hit('create a chart owned by the active PivotTable', ribbon('透视图'));
  await until(() => evaluate('Boolean(' + ui(form('标题')) + ')'), 'show PivotChart title control');
  await valueOf(form('标题'), pivotTitle);
  await hit('write the native PivotChart and chart format relationship', '.form-popover button[type=submit]');
  await waitForForm();
  const pivot = await chartPixels(pivotTitle);
  assert.equal(pivot.columnCount, 4);
  assert.ok(pivot.heights.slice(0, 3).every(height => height > pivot.heights[3]), JSON.stringify(pivot));
  await select('B4');
  await hit('inspect the actual report connection', ribbon('透视表详情'));
  await until(() => evaluate(ui('.sheet-pivot-details .sheet-pivot-charts') + '?.textContent.includes("Pivot case!ShipmentTotals")'), 'paint the new chart-to-report link');
  await shot('xlsx-74-created-pivot-chart');
  await click('.sheet-pivot-details header button');

  await saveDocument();
  assertChartAuthoringArchive(original, readFileSync(native), chartAuthoringFixture);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(native, join(savedChecklistSamples, chartAuthoringFixture));
  }
  await reopenSavedOffice(chartAuthoringFixture, grid);
  for (const [, sheet, type, title] of xlsxChartCases) {
    await switchTo(sheet);
    const pixels = await chartPixels(title);
    verifyChart(type, pixels, type === 'bar');
    if (type === 'bar') assert.equal(pixels.legend, revisedSeriesName);
    await shot('xlsx-74-reopened-' + type);
  }
  await switchTo('Pivot case');
  assert.equal((await chartPixels(pivotTitle)).columnCount, 4);
  await shot('xlsx-74-reopened-pivot-chart');
  await hit('open the reopened native series form in edit mode', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'remount native chart editing');
  await switchTo('Column case');
  await openSeries('Shipment columns');
  assert.deepEqual(await Promise.all(['系列名称','类别区域','数值区域'].map(label => evaluate(ui(form(label)) + '.value'))),
    [revisedSeriesName, categorySource('Revised data'), valueSource('Revised data')]);
  await shot('xlsx-74-reopened-native-series');
  await toggleMax(false);
  await resize(1280, 900);
  passed(...xlsxChartCases.map(([id]) => id), 'XLSX-E217', 'XLSX-E256', 'XLSX-E257');
}
