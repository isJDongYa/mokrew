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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { cases } from './pptx-chart-family-cases.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const filename = 'pptx-07-tables-and-charts.pptx';
export const pptxChartFamilyFixtures = [filename];
const paper = n => '.office-center .document-body .slide-surface[data-document-page="' + n + '"]:not([hidden])';
const target = (n,id) => paper(n) + ' [data-slide-shape="' + id + '"]';
const sha = value => createHash('sha256').update(value).digest('hex');

async function createFixture(path, tree) {
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const doc = createPptxDocumentSession(path, readFileSync(path));
  try {
    const dimensions = doc.ast().presentation.slideSize;
    for (let position = 0; position < 5; position++) doc.apply({ kind: 'presentation.addSlide', position });
    const page = index => doc.ast().presentation.slides[index];
    const bounds = (x, y, w, h) => ({
      x: Math.round(dimensions.width * x), y: Math.round(dimensions.height * y),
      width: Math.round(dimensions.width * w), height: Math.round(dimensions.height * h),
    });
    const presets = ['upArrow','donut','cube','line','arc','leftRightArrow','star8','parallelogram'];
    for (const [i,preset] of presets.entries()) doc.apply({ kind: 'presentation.addShape', slideId: page(0).id,
      name: preset, preset, shapeId: String(9001 + i), bounds: bounds(.04 + .245 * (i % 4), .105 + .45 * Math.floor(i / 4), .18, .29),
      ...(preset === 'arc' ? { fill: { kind: 'none' } } : {}) });
    for (const [i, [number, chartType, series, options]] of cases.entries()) {
      doc.apply({ kind: 'presentation.addChart', slideId: page(1 + Math.floor(i / 4)).id, shapeId: String(9101 + i),
        name: chartType, chartType, series, title: 'CTY-' + number + ' · ' + chartType,
        bounds: bounds(.02 + .49 * (i % 2), .035 + .49 * (Math.floor(i / 2) % 2), .46, .435), ...options });
    }
    writeFileSync(path, doc.serialize());
  } finally { doc.close() }
}

export async function checkPptxChartFamiliesDesktop(context) {
  const { activeDocument, evaluate, hit, host, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, tree, ui, until, passed } = context;
  const { box, drawing, edit, history, nextFrame, open, painted } = pptxGuideDesktopDriver(context);
  const path = join(project, filename);
  await createFixture(path, tree);
  const evidence = { fixture: filename, sample: sha(readFileSync(path)), probes: [], charts: [] };
  await resize(1690, 1070);
  await open(filename);
  for (const zoom of ['适应整页','缩小','放大']) {
    if (zoom !== '适应整页') await hit('change slide scale', '.slide-status-tools button[aria-label="' + zoom + '"]');
    await nextFrame();
    const probe = async (id, u, v, expected) => {
      const item = target(1, id);
      const result = await evaluate(`(() => {
        const shape = ${ui(item)}, rect = shape.getBoundingClientRect();
        const x = rect.left + rect.width * ${u}, y = rect.top + rect.height * ${v};
        const element = document.elementFromPoint(x,y);
        const hit = element?.closest('[data-slide-shape]');
        return { id:hit?.dataset.slideShape, width:rect.width, expected:${expected}, hit:hit === shape,
          ...(hit === shape === ${expected} ? {} : { element:element?.outerHTML.slice(0,260), shape:shape.outerHTML.slice(0,420) }) };
      })()`);
      evidence.probes.push({ zoom, shape: id, u, v, ...result });
      assert.equal(result.hit, expected, JSON.stringify({ zoom, shape: id, u, v, ...result }));
    };
    await probe(9002,.5,.5,false);
    await probe(9002,.5,.1,true);
    await probe(9003,.35,.6,true);
    await probe(9003,.92,.5,true);
    await probe(9004,.5,.5,true);
    await probe(9004,.5,.75,false);
    await probe(9005,.5,.24,false);
  }
  const arrow = target(1, 9001);
  const before = (await drawing('9001')).geometry;
  assert.equal(before.handles.length, 2);
  await hit('select the upward arrow', arrow);
  const handle = arrow + ' [data-adjustment-handle="0"]';
  await until(() => evaluate('Boolean(' + ui(handle) + ')'), 'upArrow has native control handles');
  await evaluate(`${ui(handle)}.dispatchEvent(new KeyboardEvent('keydown',{ key:'ArrowRight', shiftKey:true, bubbles:true }))`);
  const changed = await until(async () => {
    const next = (await drawing('9001')).geometry;
    return next.paths[0].d !== before.paths[0].d && next;
  }, 'upArrow adjustment changes its outline');
  assert.notDeepEqual(changed.textBounds, before.textBounds);
  await history('撤销');
  await until(async () => (await drawing('9001')).geometry.paths[0].d === before.paths[0].d, 'undo upArrow');
  await history('重做');
  await until(async () => (await drawing('9001')).geometry.paths[0].d === changed.paths[0].d, 'redo upArrow');
  await painted();
  await shot('pptx-geometry-up-arrow');
  await saveDocument();
  await reopenSavedOffice(filename, paper(1));
  await edit();
  assert.equal((await drawing('9001')).geometry.paths[0].d, changed.paths[0].d);
  evidence.arrow = { before: before.paths[0].d, after: changed.paths[0].d, adjustments: changed.adjustments };
  evidence.reopened = sha(readFileSync(path));
  const deck = (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  for (const n of [2,3,4,5]) {
    await hit('open chart sample ' + n, '.office-nav [data-slide-number="' + n + '"]');
    await until(() => evaluate('Boolean(' + ui(paper(n)) + ')'), 'chart sample is active');
    await nextFrame();
    for (const [i, [number, chartType]] of cases.entries()) {
      if (2 + Math.floor(i / 4) !== n) continue;
      const id = String(9101 + i);
      const canvas = target(n, id) + ' .office-chart';
      const active = await until(() => evaluate('Boolean(' + ui(canvas) + ')'), 'chart canvas ' + chartType);
      assert.ok(active);
      const frame = await box(canvas);
      assert.ok(frame.width > 110 && frame.height > 70);
      const image = await evaluate(`(() => {
        const canvas = ${ui(canvas)}, ctx = canvas.getContext('2d');
        const pixels = ctx.getImageData(0,0,canvas.width,canvas.height).data;
        let colored = 0;
        for (let p=0;p<pixels.length;p+=4) if (Math.max(pixels[p], pixels[p+1], pixels[p+2]) -
            Math.min(pixels[p], pixels[p+1], pixels[p+2]) > 50) colored++;
        const point = (x,y) => Array.from(ctx.getImageData(x*canvas.width/640,y*canvas.height/320,1,1).data);
        return { png:canvas.toDataURL(), colored, center:point(255,171), band:point(328,171) };
      })()`);
      assert.ok(image.colored > 65, 'native data pixels for ' + chartType + ' ' + image.colored);
      if (chartType === 'doughnut') {
        assert.deepEqual(image.center, [255,255,255,255]);
        assert.notDeepEqual(image.band, image.center);
      }
      const agent = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'pptx-agent-ast',
        selector: { scope: 'chart', slideId: deck.slides[n - 1].id, shapeId: id } });
      assert.equal(agent.content.pptx.chart.type, chartType);
      evidence.charts.push({ number, chartType, page: n, id, coloredPixels: image.colored, canvas: sha(image.png) });
    }
    await shot('pptx-chart-families-' + n);
  }
  assert.equal(evidence.charts.length, cases.length);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'chart-families-desktop.json'), JSON.stringify(evidence, null, 2) + '\n');
  passed('GE-01 GE-02 CTY-01 to CTY-10 preset hits, native upArrow handles and chart canvas pixels');
}

export async function checkPptxChartPickerDesktop(context) {
  const { call, evaluate, hit, mouseClick, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, ui, until, valueOf, waitForForm, passed } = context;
  const { deck, edit, history, open, painted, tab, tool } = pptxGuideDesktopDriver(context);
  const latest = async () => (await deck()).slides[0].elements.findLast(item => item.type === 'chart');
  const evidence = { created: [] };
  await resize(1760, 1080);
  await open(filename);
  const existing = await latest();
  const dialog = '.form-popover[aria-label="插入图表"]';
  const select = dialog + ' select[aria-label="类型"]';
  for (const type of ['bar','horizontal','stacked','line','pie','scatter','area','doughnut','radar','surface','stock','bubble']) {
    const chartType = ['horizontal','stacked'].includes(type) ? 'bar' : type;
    await tab('插入');
    await tool('图表');
    await until(() => evaluate('Boolean(' + ui(select) + ')'), 'open chart picker');
    await valueOf(select, type);
    await valueOf(dialog + ' input[aria-label="标题"]', 'Test ' + type);
    const preview=await evaluate(ui(dialog+' .office-slide-chart-create-preview canvas.office-chart')+'.toDataURL()');
    assert.ok(preview.length>1000);
    if (type === 'bubble') await shot('pptx-bubble-creation');
    await hit('insert a native ' + type + ' chart', dialog + ' button[type=submit]');
    await waitForForm();
    const created = await until(async () => {
      const model = await latest();
      return model?.title === 'Test ' + type && model;
    }, 'created the native ' + type + ' chart');
    assert.equal(created.chartType, chartType);
    assert.equal(created.editableData, true);
    if (type === 'horizontal') assert.equal(created.direction, 'bar');
    if (type === 'stacked') assert.equal(created.plotOptions.grouping, 'stacked');
    await painted();
    const image = target(1, created.id) + ' .office-chart';
    const visible = await until(() => evaluate(ui(image) + '?.toDataURL()'), 'paint ' + type);
    assert.ok(visible.length > 1000);
    assert.equal(sha(visible),sha(preview),type+' preview matches the chart written to the slide');
    evidence.created.push({ type, chartType, id: created.id, preview:sha(preview), image: sha(visible) });
    await history('撤销');
    await until(async () => (await latest())?.id === existing?.id, 'undo chart ' + type);
    await painted();
    if (type !== 'bubble') continue;
    await history('重做');
    await until(async () => (await latest())?.id === created.id, 'redo bubble chart');
    await painted();
    await mouseClick(target(1, created.id));
    await tab('图表工具');
    await tool('编辑图表数据');
    const grid = '.office-slide-chart-editor';
    const field = cell => grid + ' [data-source-address="Sheet1!' + cell + '"]';
    await until(() => evaluate('Boolean(' + ui(field('C2')) + ')'), 'address numeric X, Y and size columns');
    const before = await evaluate(ui(image) + '.toDataURL()');
    for (const [cell, value] of [['A2','2'],['B2','7'],['C2','8']]) {
      await evaluate(`${ui(field(cell))}.focus(); ${ui(field(cell))}.select()`);
      await call('Input.insertText', { text: value });
    }
    await until(() => evaluate(ui(grid + ' canvas') + '.toDataURL() !== ' + ui(image) + '.toDataURL()'), 'live bubble data preview');
    assert.equal(await evaluate(ui(image) + '.toDataURL()'), before);
    await shot('pptx-bubble-native-grid');
    await hit('apply three numerical edits', grid + ' button[type=submit]');
    await waitForForm();
    const point = async () => {
      const model = (await latest())?.series?.[0];
      return [model?.xValues?.[0],model?.values?.[0],model?.bubbleSizes?.[0]];
    };
    const waitPoint = (expected, message) => until(async () => (await point()).join() === expected.join(), message);
    await waitPoint([2,7,8], 'commit X, Y and size together');
    await history('撤销');
    await waitPoint([1,1,3], 'undo the bubble data grid');
    await history('重做');
    await waitPoint([2,7,8], 'redo the bubble data grid');
    await saveDocument();
    await reopenSavedOffice(filename, paper(1));
    await edit();
    await waitPoint([2,7,8], 'reopen modified bubble chart');
    evidence.bubble = { id: created.id, values: await point(), saved: sha(readFileSync(join(project, filename))) };
  }
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'chart-picker.json'), JSON.stringify(evidence, null, 2) + '\n');
  passed('PPTX chart picker inserts ten chart families and retains an edited native bubble workbook');
}
