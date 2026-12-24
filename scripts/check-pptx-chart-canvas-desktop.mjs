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
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';

const fixture = 'pptx-31-native-chart-workbooks-and-series-ranges.pptx';
export const pptxChartCanvasFixtures = [fixture];
const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
const shape = (page = 2) => paper(page) + ' [data-slide-shape="6"]';
const layer = (page = 2) => shape(page) + ' > .office-slide-chart-selection';
const canvas = (page = 2) => shape(page) + ' > canvas.office-chart';
const tool = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const show = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';

export function chartDriver(context, source=fixture) {
  const { call, evaluate, hit, openOffice, ui, until } = context;
  const base = pptxGuideDesktopDriver(context);
  const { deck, status, mouse, wait, nextFrame } = base;
  const read = async (page = 2) => (await deck()).slides[page - 1].elements.find(item => item.id === '6' && item.type === 'chart');
  const edit = async () => {
    if (await evaluate('Boolean(' + ui(tool('编辑') + '.document-mode') + ')')) await hit('edit this saved presentation', tool('编辑') + '.document-mode');
    await wait(tool('只读') + '.document-mode:not([aria-busy])', 'the presentation is editable');
  };
  const painted = async (page = 2) => {
    const rev = String((await status()).revision);
    await until(() => evaluate(ui(paper(page)) + '?.dataset.documentRevision === ' + JSON.stringify(rev)), 'paint native chart revision ' + rev);
    await wait(canvas(page), 'show the active native chart');
    await nextFrame();
  };
  const page = async number => {
    await hit('select chart slide ' + number, '.office-nav [data-slide-number="' + number + '"]');
    await painted(number);
  };
  const open = async () => {
    await openOffice(source, '.slide-surface:not([hidden])');
    await edit();
    await page(2);
    await hit('fit the chart slide', '.slide-status-tools ' + tool('适应整页'));
    await nextFrame();
  };
  const pointLabel = async () => {
    await base.tab('图表工具');
    await nextFrame();
    const button = tool('编辑单点标签') + ':not(:disabled)';
    const ribbon = '.document-ribbon:not([hidden]) ';
    const group = await until(() => evaluate(`(() => {
      const item = ${ui(ribbon + button)}?.closest('.office-tool-group');
      const mode = item?.closest('[data-office-group]')?.dataset.officeGroup;
      return mode && {mode, label: item.getAttribute('aria-label')};
    })()`), 'show single chart point label command');
    if (group.mode === 'compact') {
      await context.mouseClick(ribbon + '.office-group-trigger[aria-label="' + group.label + '"]');
    } else if (group.mode === 'hidden') {
      await context.mouseClick(ribbon + tool('更多功能组') + ':not([hidden])');
      await context.mouseClick('[role=menuitem][aria-label="' + group.label + '"]');
    }
    const action = (group.mode === 'inline' ? ribbon : '.office-group-popup ') + button;
    await wait(action, 'make the point label command available');
    await context.mouseClick(action);
    await wait('.form-popover form [aria-label="数据点"]', 'open point label controls');
  };
  const key = async (key, code, modifiers = 0) => {
    for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent', {
      type, key, code: key.length === 1 ? 'Key' + key.toUpperCase() : key, windowsVirtualKeyCode: code, modifiers,
    });
  };
  const project = (x, y, page = 2) => evaluate('(() => { const p = new DOMPoint(' + x + ',' + y + ').matrixTransform('
    + ui(layer(page)) + '.getScreenCTM()); return {x:p.x,y:p.y}; })()');
  const physical = async (x, y, page = 2) => {
    const point = await project(x, y, page);
    assert.equal(await evaluate('document.elementFromPoint(' + point.x + ',' + point.y + ') === ' + ui(canvas(page))), true,
      'the requested location reaches the actual chart canvas');
    return point;
  };
  const click = async (x, y, page = 2) => {
    const point = await physical(x, y, page);
    await mouse('mousePressed', point);
    await mouse('mouseReleased', point);
  };
  const selected = (page = 2) => evaluate(ui(shape(page)) + '?.dataset.slideChartTarget ?? ""');
  const aim = (key, number = 2) => until(async () => await selected(number) === key, 'select chart element ' + key).catch(async error => {
    const diagnostic = await evaluate('(() => { const node=' + ui(shape(number)) + '; const outline=' + ui(layer(number) + ' > rect')
      + '; return {selected:node?.dataset.slideChartTarget,box:outline?.outerHTML,notice:document.querySelector("#notice")?.textContent}; })()');
    await context.shot('selection-diagnostic');
    throw new Error(JSON.stringify(diagnostic), { cause: error });
  });
  const outline = (number = 2) => evaluate('(() => { const frame = ' + ui(layer(number) + ' > rect') + '; if (!frame) return;'
    + ' return Object.fromEntries(["x","y","width","height"].map(k=>[k,Number(frame.getAttribute(k))])); })()');
  const raster = (selector = canvas()) => evaluate(ui(selector) + '.toDataURL()');
  return { ...base, read, edit, painted, page, open, key, project, physical, click, selected, aim, outline, raster, pointLabel };
}

function archive(path) { return unzipSync(readFileSync(path)); }

export async function checkPptxChartCanvasDesktop(context) {
  const { evaluate, hit, passed, project: files, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf,
    waitForForm } = context;
  const { aim, cancel, click, edit, history, key, mouse, open, outline, page, painted, physical, present, project, raster, read,
    selected, status, pointLabel, wait } = chartDriver(context);
  await resize(1690, 1040);
  const source = join(files, fixture), original = archive(source);
  await open();
  const before = await read();
  const start = await status();
  const noHandles = async () => assert.equal(await evaluate('getComputedStyle(' + ui(shape() + ' > .office-slide-resize-handles') + ').visibility'), 'hidden');
  const moveBorder = await until(() => evaluate('(() => { const r = ' + ui(shape() + ' > .office-slide-move-border rect')
    + '?.getBoundingClientRect(); if (!r) return; const at = {x:r.left + .29*r.width,y:r.top};'
    + ' return document.elementFromPoint(at.x,at.y)?.matches(".office-slide-move-border rect") && at; })()'), 'hit the whole native chart frame');
  await mouse('mousePressed', moveBorder);
  await mouse('mouseReleased', moveBorder);
  await wait(shape() + '.office-active-object > .office-slide-resize-handles', 'show the chart object sizing handles');
  assert.equal(await selected(), '');
  assert.equal(await evaluate('getComputedStyle(' + ui(shape() + ' > .office-slide-resize-handles') + ').visibility'), 'visible');

  const originalCanvas = await raster();
  await click(570, 24);
  await aim('area:::');
  await noHandles();
  await click(100, 70);
  await aim('plot:::');
  await click(66, 125);
  await aim('axis:value::');
  await key('Escape', 27);
  await aim('plot:::');
  await click(175, 254);
  await aim('axis:category::');
  await key('Escape', 27);
  await aim('plot:::');
  await click(320, 20);
  await aim('title:::');
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(layer() + ' ellipse') + ').length'), 4);
  await click(320, 310);
  await aim('legend:::');

  const min = before.chartAppearance.scale.min ?? 0;
  const max = before.chartAppearance.scale.max ?? Math.max(...before.series.flatMap(item => item.values), 1);
  const top = 49, bottom = 241, left = 71, right = 613;
  const step = (right - left) / before.series[0].values.length;
  const xBar = left + step / 2 - Math.min(65, step * .76 / before.series.length) / 2;
  const yBar = bottom - ((before.series[0].values[0] - min) / (max - min)) * (bottom - top) / 2;
  const bar = await physical(xBar - 18,yBar);
  const other = await physical(170,95);
  await mouse('mousePressed', bar);
  await aim('series::0:');
  const seriesBox = await outline();
  await mouse('mouseMoved', other);
  await mouse('mouseReleased', other);
  assert.equal(await selected(), 'series::0:');
  assert.equal(await raster(), originalCanvas);
  assert.equal((await status()).revision, start.revision);
  await click(xBar - 18,yBar);
  await aim('point::0:0');
  assert.ok((await outline()).width < seriesBox.width);
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(layer() + ' ellipse') + ').length'), 0);
  await noHandles();
  for (const [caption, theme] of [['深色','dark'], ['浅色','light']]) {
    await switchDesktopTheme(context, caption, theme);
    assert.equal(await selected(), 'point::0:0');
    assert.equal(await raster(), originalCanvas);
    await shot('pptx-090-' + theme + '-point-selection');
  }
  await evaluate(ui(shape()) + '.focus({preventScroll:true})');
  for (const target of ['series::0:', 'plot:::', 'area:::', '']) {
    await key('Escape',27);
    await aim(target);
  }
  assert.equal(await evaluate('getComputedStyle(' + ui(shape() + ' > .office-slide-resize-handles') + ').visibility'), 'visible');
  await key('Escape',27);
  assert.equal(await evaluate(ui(shape()) + '.classList.contains("office-active-object")'), false);

  const drag = async ({ kind, at, by, get, cancelFirst = false }) => {
    await click(...at);
    await aim(kind);
    const origin = await outline();
    const initial = await read();
    const revision = await status();
    const source = await raster();
    const startPoint = await physical(...at);
    const nextPoint = await project(at[0] + by[0], at[1] + by[1]);
    const perform = async cancelDrag => {
      await mouse('mousePressed', startPoint);
      await mouse('mouseMoved', nextPoint);
      await wait(layer() + '[data-slide-chart-dragging]', 'paint the local chart translation before native write');
      assert.notEqual(await raster(), source);
      assert.equal((await status()).revision, revision.revision);
      const frame = await outline();
      assert.ok(Math.abs(frame.x - origin.x - by[0]) < 1.5, JSON.stringify({ kind, frame, origin, by }));
      assert.ok(Math.abs(frame.y - origin.y - by[1]) < 1.5, JSON.stringify({ kind, frame, origin, by }));
      assert.equal(await evaluate('Boolean(document.querySelector("[contenteditable=true][data-slide-inline-editor]"))'), false);
      const live = await raster();
      await shot('pptx-091-' + kind.replaceAll(':', '-').replace(/-+$/u, '') + '-live');
      if (cancelDrag) {
        await cancel();
        await mouse('mouseReleased', nextPoint);
        assert.equal(await raster(), source);
        assert.equal((await status()).cursor, revision.cursor);
        return;
      }
      await mouse('mouseReleased', nextPoint);
      const moved = await until(async () => {
        const chart = await read();
        const layout = get(chart);
        return layout?.xMode === 'edge' && layout.yMode === 'edge' && chart;
      }, 'write the native chart element manual layout');
      await painted();
      assert.equal((await status()).cursor, revision.cursor + 1);
      assert.equal(await raster(), live);
      assert.deepEqual(moved.bounds, initial.bounds);
      assert.deepEqual(moved.series, initial.series);
      assert.equal(await selected(), kind);
      const position = get(moved);
      assert.ok(Math.abs(position.x * 640 - frame.x) < .05);
      assert.ok(Math.abs(position.y * 320 - frame.y) < .05);
      await history('撤销');
      await painted();
      assert.deepEqual(get(await read()), get(initial));
      assert.equal(await raster(), source);
      await history('重做');
      await painted();
      assert.deepEqual(get(await read()), position);
      assert.equal(await raster(), live);
      return position;
    };
    if (cancelFirst) await perform(true);
    return perform(false);
  };
  const title = await drag({ kind: 'title:::', at: [320, 20], by: [100, 47],
    get: chart => chart.chartAppearance.titleLayout, cancelFirst: true });
  const legend = await drag({ kind: 'legend:::', at: [320, 310], by: [-90, -84],
    get: chart => chart.chartAppearance.legend.layout });
  const axis = await drag({ kind: 'axis-title:category::', at: [340, 269], by: [112, -18],
    get: chart => chart.chartAppearance.axisTitleLayouts.category });
  const autoX = xBar + step * 2;
  const autoY = bottom - ((before.series[0].values[2] - min) / (max - min)) * (bottom - top) / 2;
  const inheritedLabel = await drag({ kind: 'label::0:2', at: [autoX, autoY - 4], by: [-45, 38],
    get: chart => chart.chartAppearance.series[0].points.find(point => point.index === 2)?.layout });

  await pointLabel();
  const form = '.form-popover form';
  await valueOf(form + ' [aria-label="数据点"]', '0:0');
  await evaluate(ui(form + ' [aria-label="标签内容"]') + '.value = "Batch 31"');
  await evaluate(ui(form) + '.requestSubmit()');
  await waitForForm();
  await until(async () => (await read()).chartAppearance.series[0].points.some(item => item.index === 0), 'author the visible point label');
  await painted();
  const yData = bottom - ((before.series[0].values[0] - min) / (max - min)) * (bottom - top);
  const label = await drag({ kind: 'label::0:0', at: [xBar, yData - 10], by: [48, -31],
    get: chart => chart.chartAppearance.series[0].points.find(point => point.index === 0)?.layout });

  const native = await read();
  const after = await raster();
  await saveDocument();
  const saved = archive(source);
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(original).filter(name => Buffer.compare(original[name], saved[name]) !== 0), [native.partPath]);
  const reopenName = 'pptx-090-091-chart-element-layouts-reopened.pptx';
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, reopenName));
  await reopenSavedOffice(fixture, '.slide-surface:not([hidden])');
  await edit();
  await page(2);
  const reopened = await read();
  assert.deepEqual(reopened.chartAppearance.titleLayout, title);
  assert.deepEqual(reopened.chartAppearance.legend.layout, legend);
  assert.deepEqual(reopened.chartAppearance.axisTitleLayouts.category, axis);
  assert.deepEqual(reopened.chartAppearance.series[0].points.find(point => point.index === 0).layout, label);
  const inherited = reopened.chartAppearance.series[0].points.find(point => point.index === 2);
  assert.deepEqual(inherited.layout, inheritedLabel);
  assert.equal(inherited.text, undefined);
  assert.equal(reopened.chartAppearance.labels.showValue, true);
  assert.equal(await raster(), after);

  await page(3);
  await click(78, 68, 3);
  await aim('plot:::', 3);
  const bounds = await outline(3);
  const control = await read(3);
  const line = control.series[0];
  const scale = control.chartAppearance.scale;
  const least = scale.min ?? Math.min(0, ...line.values), highest = scale.max ?? Math.max(1, ...line.values);
  const pointX = bounds.x + bounds.width * .5 / line.values.length;
  const pointY = bounds.y + bounds.height * (1 - (line.values[0] - least) / (highest - least));
  const stable = await status();
  await click(pointX, pointY, 3);
  await aim('series::' + line.index + ':', 3);
  await click(pointX, pointY, 3);
  await aim('point::' + line.index + ':0', 3);
  assert.equal((await status()).cursor, stable.cursor);
  await shot('pptx-090-line-chart-point-selection');
  await page(2);
  await present();
  await wait(show + ' canvas.office-chart', 'paint the final chart on the audience stage');
  assert.equal(await raster(show + ' canvas.office-chart'), after);
  assert.equal(await evaluate('Boolean(' + ui(show + ' .office-slide-chart-selection') + ')'), false);
  await shot('pptx-090-091-native-chart-layouts-in-show');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-chart-canvas-proof.json'), JSON.stringify({
    nativeBounds: native.bounds, title, legend, axis, label, inheritedLabel, unchangedChartSeries: reopened.series, chartPart: native.partPath,
    embeddedWorkbook: native.sourceWorkbook.partPath, selectedSeriesBounds: seriesBox,
  }, null, 2));
  passed('PPTX-090 PPTX-091 PPTX-UI-026 PPTX-UI-036');
}

export async function checkPptxChartLocalToolsDesktop(context) {
  const { evaluate, hit, passed, project: files, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { aim, click, edit, history, key, open, page, painted, present, raster, read, selected, status, pointLabel, tab, wait } = chartDriver(context);
  await resize(1690,1040);
  const source = join(files, fixture), original = archive(source);
  await open();
  const originalChart = await read(), other = await read(3);
  const originalRaster = await raster();
  const cursor = (await status()).cursor;
  const panel = name => '.office-slide-chart-tool[data-chart-tool="' + name + '"]';
  const chartAction = caption => hit(caption, '.document-ribbon ' + tool(caption) + ':not(:disabled)');
  const popup = async (name, caption) => {
    await chartAction(caption);
    await until(() => evaluate(`(() => {
      const panel = ${ui(panel(name))};
      const anchor = ${ui('.document-ribbon ' + tool(caption))};
      if (!panel || !anchor) return false;
      const bounds = panel.getBoundingClientRect();
      const control = anchor.getBoundingClientRect();
      const style = getComputedStyle(panel);
      return style.position === 'absolute' && style.visibility === 'visible' && style.opacity === '1' &&
        style.backgroundColor !== 'rgba(0, 0, 0, 0)' &&
        bounds.left >= 0 && bounds.top >= 0 &&
        bounds.right <= innerWidth + 1 && bounds.bottom <= innerHeight + 1 &&
        bounds.right > control.left && bounds.left < control.right &&
        (Math.abs(bounds.top - control.bottom) < 10 || Math.abs(bounds.bottom - control.top) < 10);
    })()`), 'show the themed chart ' + name + ' panel beside its ribbon control');
  };
  const hidden = item => item.chartAppearance.hiddenSeries ?? [];
  const y = val => 241 - (val - (originalChart.chartAppearance.scale.min ?? 0))
    / ((originalChart.chartAppearance.scale.max ?? 52) - (originalChart.chartAppearance.scale.min ?? 0)) * (241 - 49);
  const at = [71 + (613-71) / 2 + 32.5 + 18, (y(originalChart.series[1].values[1]) + 241) / 2];
  // Activate the chart first. Further clicks drill into the series and point.
  await click(...at);
  await aim('area:::');
  await click(...at);
  await aim('series::1:');
  await click(...at);
  await aim('point::1:1');
  await pointLabel();
  assert.equal(await evaluate(ui('.form-popover form [aria-label="数据点"]') + '.value'), '1:1');
  await key('Escape',27);
  await popup('elements','图表元素');
  const elementPanel = panel('elements');
  assert.match(await evaluate(ui(elementPanel + ' h3') + '.textContent'), /数据点/u);
  assert.equal(await evaluate(ui(elementPanel + ' input[type="text"]') + '.value'), 'Batch 32');
  await shot('pptx-092-bound-point-element-editor');
  await evaluate(ui(elementPanel + ' input[type="text"]') + '.value = "Batch 32 limit"');
  await hit('apply the label to the selected native point', elementPanel + ' ' + tool('应用'));
  const changed = await until(async () => {
    const item = await read();
    return item.chartAppearance.series[1].points.some(point => point.index === 1 && point.text === 'Batch 32 limit') && item;
  }, 'apply the element edit to native series 1 point 1');
  await painted();
  assert.equal((await status()).cursor, cursor + 1);
  assert.equal(changed.chartAppearance.series[0].points.length, 0);
  assert.deepEqual(await read(3), other);

  await popup('styles','图表样式');
  const preview = selector => evaluate(ui(selector) + '.toDataURL()');
  const stylePanel = panel('styles');
  const current = changed.chartAppearance.style;
  const preset = current === 26 ? 10 : 26;
  const afterLabel = await raster();
  await until(() => evaluate(`[${ui(stylePanel + ' [data-chart-style="10"] canvas')},${ui(stylePanel + ' [data-chart-style="26"] canvas')}].every(Boolean)`),
    'render both deferred chart style thumbnails');
  assert.notEqual(await preview(stylePanel + ' [data-chart-style="10"] canvas'), await preview(stylePanel + ' [data-chart-style="26"] canvas'));
  const cards = await evaluate(`[...${ui(stylePanel)}.querySelectorAll('[data-chart-style]')].map(card => {
    const { width, height } = card.querySelector('canvas').getBoundingClientRect();
    return { width, height, active: card.getAttribute('aria-pressed') === 'true', style: Number(card.dataset.chartStyle) };
  })`);
  assert.ok(cards[0].width > 0 && cards[0].height > 0);
  assert.ok(Math.abs(cards[0].width - cards[1].width) <= 1 && Math.abs(cards[0].height - cards[1].height) <= 1);
  assert.deepEqual(cards.filter(card => card.active).map(card => card.style), [current]);
  assert.equal(await raster(), afterLabel);
  assert.equal(await selected(), 'point::1:1');
  await shot('pptx-092-chart-style-gallery');
  await hit('apply the source chart style', stylePanel + ' [data-chart-style="' + preset + '"]');
  await until(async () => (await read()).chartAppearance.style === preset, 'save style on the selected native chart only');
  await painted();
  const visible = await raster();
  assert.notEqual(visible, afterLabel);
  assert.equal((await status()).cursor, cursor + 2);

  await popup('filters','图表筛选');
  const filters = panel('filters');
  const one = filters + ' [data-chart-series="1"]';
  const zero = filters + ' [data-chart-series="0"]';
  const applyFilter = filters + ' ' + tool('应用筛选');
  assert.equal(await evaluate(ui(zero) + '.checked'), true);
  assert.equal(await evaluate(ui(one) + '.checked'), true);
  await hit('hide the first series in the local draft', zero);
  await until(() => evaluate(ui(zero) + '.checked === false'), 'read the selected series checkbox');
  assert.notEqual(await preview(filters + ' .office-slide-chart-filter-preview canvas'), visible);
  assert.equal(await raster(), visible);
  assert.equal((await status()).cursor, cursor + 2);
  await hit('attempt to remove every series from the chart', one);
  assert.equal(await evaluate(ui(applyFilter) + '.disabled'), true);
  assert.match(await evaluate(ui(filters + ' output') + '.textContent'), /至少显示一个数据系列/u);
  await hit('keep the selected point series visible', one);
  await shot('pptx-092-native-series-filter-draft');

  await page(3);
  assert.equal(await evaluate('Boolean(' + ui(filters) + ')'), false);
  assert.deepEqual(await read(3), other);
  assert.deepEqual(hidden(await read()), []);
  assert.equal((await status()).cursor, cursor + 2);
  await page(2);
  await painted();
  const firstBar = [71 + (613-71) / 6 - 32.5 - 18, (y(originalChart.series[0].values[0]) + 241) / 2];
  await click(570, 24);
  await aim('area:::');
  await click(...firstBar);
  await aim('series::0:');
  await tab('图表工具');
  await popup('filters','图表筛选');
  await hit('uncheck the first native series', zero);
  await hit('commit the chart series filter', applyFilter);
  const filtered = await until(async () => {
    const item = await read();
    return hidden(item).length === 1 && hidden(item)[0] === 0 && item;
  }, 'apply the native series filter');
  await painted();
  await aim('plot:::');
  const singleSeries = await raster();
  assert.notEqual(singleSeries, visible);
  assert.deepEqual(filtered.series, originalChart.series);
  assert.equal((await status()).cursor, cursor + 3);

  await history('撤销');
  await painted();
  assert.deepEqual(hidden(await read()), []);
  assert.equal(await raster(), visible);
  await history('撤销');
  await painted();
  assert.equal((await read()).chartAppearance.style, originalChart.chartAppearance.style);
  assert.equal(await raster(), afterLabel);
  await history('撤销');
  await painted();
  assert.equal((await read()).chartAppearance.series[1].points.length, 0);
  assert.equal(await raster(), originalRaster);
  for (let i = 0; i < 3; i++) {
    await history('重做');
    await painted();
  }
  assert.equal(await raster(), singleSeries);

  await saveDocument();
  const saved = archive(source);
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(original).filter(name => Buffer.compare(original[name], saved[name]) !== 0), [filtered.partPath]);
  const xml = Buffer.from(saved[filtered.partPath]).toString();
  assert.match(xml, /<c15:filteredBarSeries[\s>].*?<c15:ser>.*?<c:idx val="0"/su);
  assert.equal(xml.match(/<c:ser>/gu)?.length, 1);
  const name = 'pptx-092-filtered-chart-and-local-label-reopened.pptx';
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, name));
  await reopenSavedOffice(fixture, '.slide-surface:not([hidden])');
  await edit();
  await page(2);
  const cold = await read();
  assert.equal(cold.chartAppearance.style, preset);
  assert.deepEqual(hidden(cold), [0]);
  assert.deepEqual(cold.series, originalChart.series);
  assert.equal(cold.chartAppearance.series[1].points[0].text, 'Batch 32 limit');
  assert.equal(await raster(), singleSeries);
  await present();
  await wait(show + ' canvas.office-chart', 'show the saved filtered chart on the audience stage');
  assert.equal(await raster(show + ' canvas.office-chart'), singleSeries);
  await shot('pptx-092-filtered-chart-in-show');
  await key('Escape',27);

  await click(320,20);
  await aim('title:::');
  await tab('图表工具');
  await popup('filters','图表筛选');
  assert.equal(await evaluate(ui(zero) + '.checked'), false);
  assert.equal(await evaluate(ui(one) + '.checked'), true);
  await hit('restore the retained series after reopening the native package', zero);
  await hit('commit the restored series visibility', applyFilter);
  await until(async () => hidden(await read()).length === 0, 'restore the persisted filtered native series');
  await painted();
  assert.equal(await raster(), visible);
  await saveDocument();
  const restored = Buffer.from(archive(source)[filtered.partPath]).toString();
  assert.doesNotMatch(restored, /filteredBarSeries/u);
  assert.equal(restored.match(/<c:ser>/gu)?.length, 2);
  if (savedChecklistSamples) {
    copyFileSync(source, join(savedChecklistSamples, 'pptx-092-filtered-series-restored.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-chart-local-tools-proof.json'), JSON.stringify({
      point: '1:1', text: 'Batch 32 limit', style: preset, hidden: hidden(cold), preservedSeries: cold.series,
      relatedWorkbook: cold.sourceWorkbook.partPath, modifiedChart: cold.partPath, chartOnOtherSlide: other.partPath,
    }, null, 2));
  }
  passed('PPTX-092 PPTX-UI-036');
}
