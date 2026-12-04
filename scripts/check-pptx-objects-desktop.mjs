import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const contourFixture = 'pptx-43-native-contours-and-fills.pptx';
const tableFixture = 'pptx-44-native-table-conflicting-borders.pptx';
const chartFixture = 'pptx-33-native-chart-series-axes-and-data-table.pptx';
export const pptxObjectsFixtures = [contourFixture, tableFixture, chartFixture];

export async function checkPptxObjectsDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, ui, waitForForm } = context;
  const slide = '.document-body .slide-surface';
  const page = number => slide + '[data-document-page="' + number + '"]:not([hidden])';
  const shape = (id, pageNumber = 1, editing = false) =>
    page(pageNumber) + ' [data-' + (editing ? 'slide-shape="' : 'slide-text-object="slide:') + id + '"]';
  const vector = (id, pageNumber = 1) => shape(id, pageNumber) + ' > .office-slide-geometry';
  const shapePath = (id, pageNumber = 1) => vector(id, pageNumber) + ' > path';
  const caption = name => 'button[aria-label=' + JSON.stringify(name) + ']';
  const ribbon = selector => '.document-ribbon:not([hidden]) ' + selector;
  const exists = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const live = async () => host.runtime.dispatch('document.preview', { id: await activeDocument() });
  const liveShape = async id => (await live()).content.presentation.slides[0].elements.find(shape => shape.id === id);

  async function verifyVector() {
    await exists(shapePath(4), 'native custom contour');
    assert.match(await evaluate(ui(shapePath(4)) + '.getAttribute("d")'), / C .* Q .* Z$/u);
    await exists(vector(4) + ' > path:nth-of-type(2)[d*=" A "]', 'custom arc path');
    assert.equal(await evaluate(ui(shapePath(8)) + '.getAttribute("d")'), 'M 0 0 L 1729000 0 L 1729000 1180000 L 2660000 1180000');
    await exists(vector(8) + ' marker[viewBox]', 'authored connector markers');
    assert.deepEqual(await evaluate(`(() => {
      const el = ${ui(shapePath(8))};
      return [el.getAttribute('stroke-linecap'), el.getAttribute('stroke-linejoin'),
        el.getAttribute('stroke-miterlimit'), !!el.getAttribute('marker-start'), !!el.getAttribute('marker-end'),
        getComputedStyle(el).strokeDasharray !== 'none'];
    })()`), ['round','miter','8',true,true,true]);
    const nested = await evaluate(`(() => {
      const outer = ${ui(shape(10))}, inner = ${ui(shape(11))};
      const outerFrame = new DOMMatrix(getComputedStyle(outer).transform);
      const innerFrame = new DOMMatrix(getComputedStyle(inner).transform);
      const combined = outerFrame.multiply(innerFrame);
      const back = new DOMPoint(65, 21).matrixTransform(combined).matrixTransform(combined.inverse());
      return { b: innerFrame.b, c: innerFrame.c, x: back.x, y: back.y };
    })()`);
    const scaleRatio = (3500000/2600000)/(800000/900000);
    assert.ok(Math.abs(nested.b - Math.sin(Math.PI/12)/scaleRatio) < .001, JSON.stringify(nested));
    assert.ok(Math.abs(nested.c - Math.sin(Math.PI/12)*scaleRatio) < .001, JSON.stringify(nested));
    assert.ok(Math.abs(nested.x - 65) < .001 && Math.abs(nested.y - 21) < .001);
    assert.equal(await evaluate(ui(shapePath(12)) + '.style.fill.toLowerCase()'), 'rgb(52, 92, 105)');
    assert.match(await evaluate(ui(vector(17)) + '.style.filter'), /^drop-shadow\(/u);
  }
  async function verifyPaint(colors, patternColors) {
    await exists(vector(5) + ' linearGradient', 'authored gradient fill on the page');
    const expected = colors.map(color => color.toLowerCase());
    const stops = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(vector(5) + ' stop')}), node =>
      [node.getAttribute('offset'), node.getAttribute('stop-color').toLowerCase(), node.getAttribute('stop-opacity')])`);
    assert.deepEqual(stops, [['0%',expected[0],'1'], ['45%','#65bcad','0.65'], ['100%',expected[1],'1']]);
    await exists(vector(6) + ' pattern', 'authored pattern paint on the page');
    assert.deepEqual(await evaluate(`(() => {
      const pattern = ${ui(vector(6) + ' pattern')};
      return [pattern.querySelector('path').getAttribute('stroke').toLowerCase(),
        pattern.querySelector('rect').getAttribute('fill').toLowerCase()];
    })()`), patternColors.map(color => color.toLowerCase()));
  }
  async function goto(number) {
    await exists('.slide-picker', 'slide number selector');
    await valueOf('.slide-picker', String(number));
    await exists(page(number), 'slide ' + number + ' is mounted');
  }
  async function singlePage() {
    await hit('single-slide reading', '.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
  }
  async function form(name, values) {
    await hit(name, ribbon(caption(name) + ':not(:disabled)'));
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
      for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
        form.querySelector('[aria-label=' + JSON.stringify(label) + ']').value = value;
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  }

  await resize(1536, 950);
  await openOffice(contourFixture, slide);
  await singlePage();
  await goto(1);
  await verifyVector();
  await verifyPaint(['#1F7188','#CCD6A6'], ['#A24528','#FBE5B1']);
  for (const id of [14,15]) {
    await until(() => evaluate('Boolean(' + ui(vector(id) + ' pattern image') + '?.getAttribute("href"))'), 'resource linked to shape ' + id);
  }
  assert.ok(await evaluate('Number(' + ui(vector(15) + ' pattern') + '.getAttribute("width")) < 1300000'));
  await evaluate(ui(shape(4)) + ".scrollIntoView({block:'center', inline:'center'})");
  await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true)))))');
  const point = await evaluate(`(() => {
    const frame = ${ui(shape(4))}.getBoundingClientRect();
    return { x: Math.round(frame.x + frame.width * .12), y: Math.round(frame.y + frame.height * .66) };
  })()`);
  const image = await loadImage(Buffer.from((await call('Page.captureScreenshot', { format: 'png' })).data, 'base64'));
  const dimensions = await evaluate('[innerWidth,innerHeight]');
  const bitmap = createCanvas(image.width, image.height);
  const painter = bitmap.getContext('2d');
  painter.drawImage(image,0,0);
  const rgba = [...painter.getImageData(Math.floor(point.x * image.width / dimensions[0]),
    Math.floor(point.y * image.height / dimensions[1]),1,1).data];
  const blend = [Math.round(88*.76+243*.24),Math.round(169*.76+203*.24),Math.round(140*.76+132*.24)];
  await shot('checklist-pptx-43-native-contour-before');
  assert.ok(blend.every((component,i) => Math.abs(component - rgba[i]) < 12), JSON.stringify({ rgba, blend, point }));
  await goto(2);
  await exists(shape(5,2) + ' .slide-text-link[href="https://example.org/inspection-reference"]', 'authored text link in the reader');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(shape(5,2) + ' [data-slide-field]')}), node => [node.dataset.slideField,node.textContent])`),
    [['datetime1','December 3, 2026'],['slidenum','2']]);
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(shape(5,2) + ' .slide-paragraph-marker')}), node => node.textContent)`), ['3.','•']);
  await shot('checklist-pptx-43-text-paragraphs-and-links');
  await goto(1);
  await hit('open slide editor', caption('编辑') + '.document-mode');
  await exists(shape(4,1,true), 'editable native contour');
  await evaluate(ui(shape(4,1,true)) + ".scrollIntoView({block:'center', inline:'center'})");
  const nativeHit = await evaluate(`(() => {
    const node = ${ui(shape(4,1,true))};
    const r = node.getBoundingClientRect();
    const at = (x,y) => document.elementFromPoint(r.x+r.width*x,r.y+r.height*y)?.closest('[data-slide-shape]')?.dataset.slideShape;
    return [at(.12,.66), at(.04,.08) ?? ''];
  })()`);
  assert.equal(nativeHit[0], '4');
  assert.notEqual(nativeHit[1], '4');
  passed('PPTX-P133','PPTX-R028','PPTX-R029','PPTX-R030','PPTX-R031','PPTX-R032','PPTX-R033','PPTX-R043');
  await hit('select gradient shape', shape(5,1,true));
  await form('渐变填充', { 起始颜色: '#123456', 结束颜色: '#91e6b6', 渐变角度: 115 });
  await until(async () => (await liveShape('5')).fill.angle === 115, 'native gradient change is visible');
  await hit('select the patterned native shape', shape(6,1,true));
  await form('图案填充', { 图案: 'ltUpDiag', 前景色: '#603384', 背景色: '#fff2ed' });
  await hit('select the freeform outline', shape(4,1,true));
  await valueOf(ribbon('input[aria-label="形状轮廓"]:not(:disabled)'), '#3e5da5');
  await until(async () => (await liveShape('4')).line.color.toLowerCase() === '#3e5da5', 'the native freeform outline is updated');
  await hit('select the original picture-filled shape', shape(14,1,true));
  await valueOf(ribbon('input[aria-label="形状填充"]:not(:disabled)'), '#2e8490');
  await until(async () => (await liveShape('14')).fill.kind === 'solid', 'the native picture shape is refilled as a solid');
  await saveDocument();
  const savedPath = join(project, contourFixture);
  const zip = unzipSync(readFileSync(savedPath));
  const saved = Buffer.from(zip['ppt/slides/slide1.xml']).toString();
  assert.match(saved, /<a:lin ang="6900000" scaled="0"\s*\/>/u);
  assert.match(saved, /<a:pattFill prst="ltUpDiag">/u);
  assert.match(saved, /<a:ln w="38100" cap="rnd">.*?<a:srgbClr val="3E5DA5"\s*\/>.*?<a:prstDash val="dashDot"\s*\/>\s*<a:bevel\s*\/>/su);
  assert.ok(zip['ppt/media/geometry-texture.png']);
  assert.ok(zip['ppt/ink/geometry-review.xml']);
  await reopenSavedOffice(contourFixture, slide);
  await verifyVector();
  await verifyPaint(['#123456','#91E6B6'], ['#603384','#FFF2ED']);
  assert.equal(await evaluate(ui(shapePath(14)) + '.style.fill.toLowerCase()'), 'rgb(46, 132, 144)');
  assert.equal(await evaluate(ui(shapePath(4)) + '.style.stroke.toLowerCase()'), 'rgb(62, 93, 165)');
  await shot('checklist-pptx-43-contour-paints-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(savedPath, join(savedChecklistSamples, 'pptx-43-contours-and-fills-desktop-reopened.pptx'));
  }
  passed('PPTX-E176','PPTX-E177','PPTX-E179','PPTX-E180');
  await toggleMax(false);

  await openOffice(tableFixture, slide);
  const merged = page(1) + ' td[data-slide-cell="6:cell:1:1"]';
  await exists(merged, 'native merged table anchor');
  assert.deepEqual(await evaluate('[' + ui(merged) + '.rowSpan,' + ui(merged) + '.colSpan,' + ui(merged) + '.textContent]'),
    [2,2,'Pressure isolated']);
  assert.equal(await evaluate(ui(page(1) + ' td[data-slide-cell="6:cell:2:2"]') + ' === null'), true);
  assert.equal(await evaluate('getComputedStyle(' + ui(merged) + ').backgroundColor === "rgba(0, 0, 0, 0)"'), false);
  await exists(page(1) + ' [data-slide-table-border][stroke="#BA633A"]', 'authored table border');
  await exists(page(1) + ' [data-slide-table-border="v:3:1"][stroke="#256A91"]', 'shared edge uses the stronger authored border');
  await shot('checklist-pptx-44-merged-table-rendering');
  passed('PPTX-R042');
  await toggleMax(false);

  await openOffice(chartFixture, slide);
  await goto(2);
  const chart = page(2) + ' canvas.office-chart';
  await exists(chart, 'cached native chart renders to a visible canvas');
  assert.ok(await evaluate(`(() => {
    const canvas = ${ui(chart)};
    const data = canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
    const colors = new Set();
    for (let p=0;p<data.length;p+=4) {
      if (data[p+3] > 32 && Math.max(data[p], data[p+1], data[p+2]) - Math.min(data[p], data[p+1], data[p+2]) > 40) {
        colors.add([data[p],data[p+1],data[p+2]].join(','));
      }
    }
    return colors.size > 1 && canvas.getBoundingClientRect().width > 100;
  })()`));
  assert.deepEqual((await live()).content.presentation.slides[1].elements.find(shape => shape.type === 'chart').series.map(series => series.values),
    [[42,39,52],[35,35,35]]);
  await shot('checklist-pptx-33-cached-series-rendering');
  passed('PPTX-R044');
  await toggleMax(false);
}
