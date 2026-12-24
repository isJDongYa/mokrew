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
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const contourFixture = 'pptx-43-native-contours-and-fills.pptx';
const tableFixture = 'pptx-44-native-table-conflicting-borders.pptx';
const chartFixture = 'pptx-33-native-chart-series-axes-and-data-table.pptx';
const aspectFixture = 'pptx-04-classic-aspect-ratio.pptx';
export const pptxObjectsFixtures = [contourFixture, tableFixture, chartFixture, aspectFixture];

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
  const saveWitness = file => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, file));
  };
  function changedParts(file, before, names) {
    const after = unzipSync(readFileSync(join(project, file)));
    assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
    assert.deepEqual(Object.keys(before).filter(name => !Buffer.from(before[name]).equals(after[name])).sort(), names);
    return after;
  }
  async function editNative(change) {
    await hit('open presentation editor', caption('编辑') + '.document-mode');
    const id = await activeDocument();
    await until(async () => (await host.runtime.dispatch('document.status', { id })).mode === 'edit', 'native edit mode');
    const { revision } = await host.runtime.dispatch('document.status', { id });
    const update = await host.runtime.dispatch('document.command', { id, revision, command: change });
    assert.equal(update.revision, revision + 1);
  }
  async function verifyCanvasRatio(width, height, pages) {
    const model = (await live()).content.presentation;
    assert.deepEqual([model.slideSize.width, model.slideSize.height, model.slides.length], [width, height, pages]);
    for (let number = 1; number <= pages; number++) {
      await goto(number);
      const measured = await evaluate('(() => { const r = ' + ui(page(number)) + '.getBoundingClientRect(); ' +
        'return { width: r.width, height: r.height }; })()');
      assert.ok(measured.width > 100 && measured.height > 100 && Math.abs(measured.width - measured.height * width / height) < 1,
        JSON.stringify(measured));
    }
  }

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
    const padding = await evaluate(`(() => {
      const text = ${ui(shape(4) + ' .slide-text-box')};
      return [parseFloat(text.style.left),parseFloat(text.style.top)];
    })()`);
    assert.ok(Math.abs(padding[0] - 17) < .01 && Math.abs(padding[1] - 25) < .01, JSON.stringify(padding));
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
  async function fitPage() {
    await hit('fit entire source slide', '.document-reading-controls:not([hidden]) button[aria-label="适应整页"]');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  }
  async function verifyTextAndEffects() {
    await goto(2);
    const box = shape(5,2) + ' .slide-text-box';
    const line = box + ' .slide-text-paragraph';
    await exists(line, 'the native text box exposes its paragraphs after layout');
    await exists(shape(5,2) + ' .slide-text-link[href="https://example.org/inspection-reference"]', 'authored text link in the reader');
    assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(shape(5,2) + ' [data-slide-field]')}), node => [node.dataset.slideField,node.textContent])`),
      [['datetime1','December 3, 2026'],['slidenum','2']]);
    assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(shape(5,2) + ' .slide-paragraph-marker')}), node => node.textContent)`), ['3.','•']);
    const styles = await evaluate(`(() => {
      const box = ${ui(box)}, [first,second] = box.querySelectorAll('.slide-text-paragraph');
      const [start,link] = first.querySelectorAll(':scope > :not(.slide-paragraph-marker)');
      const computed = getComputedStyle(box), p = getComputedStyle(first), s = getComputedStyle(start), l = getComputedStyle(link);
      const points = value => parseFloat(value) * 12192000 / (${ui(page(2))}.getBoundingClientRect().width * 12700);
      return { texts:[first.textContent,second.textContent],bold:s.fontWeight, sizes:parseFloat(s.fontSize)/parseFloat(l.fontSize),
        letter:parseFloat(s.letterSpacing)/parseFloat(s.fontSize), line:parseFloat(p.lineHeight)/parseFloat(p.fontSize),
        before:points(p.marginBlockStart), after:points(p.marginBlockEnd), justify:computed.justifyContent,
        padding:[computed.paddingLeft,computed.paddingTop,computed.paddingRight,computed.paddingBottom].map(points) };
    })()`);
    assert.deepEqual(styles.texts, ['3.Field check Reference','•Record date December 3, 2026 on slide 2']);
    assert.equal(styles.bold,'700');
    assert.ok(Math.abs(styles.sizes - 21/17) < .01 && Math.abs(styles.letter - 1.2/21) < .01, JSON.stringify(styles));
    assert.ok(Math.abs(styles.line - 1.3*.95) < .01 && Math.abs(styles.before/styles.after - 9/6) < .01, JSON.stringify(styles));
    assert.match(styles.justify, /center/u);
    assert.ok(styles.padding.every((value,index) => Math.abs(value - [18.5,9.8,13.6,5.4][index]) < .08), JSON.stringify(styles));
    await exists(vector(6,2) + '[data-shape-glow]', 'authored glow filter paints on the native shape');
    await exists(shape(7,2) + ' [data-shape-reflection]', 'authored reflection has a faded mirror');
    await exists(vector(8,2) + '[data-shape-soft-edge]', 'authored soft edge is present');
    await exists(vector(9,2) + '[data-shape-blur]', 'authored general blur paints on the native shape');
    const blur = await evaluate(`(() => {
      const holder = ${ui(shape(9,2))}, vector = ${ui(vector(9,2))};
      const filter = holder.querySelector('filter[id^="pptx-shape-blur-"]');
      const radius = filter.querySelector('feGaussianBlur').getAttribute('stdDeviation').split(' ').map(Number);
      const bounds = holder.getBoundingClientRect();
      const y = bounds.top + bounds.height/2;
      return { id:filter.id, style:vector.style.filter, radius, grow:Number(filter.getAttribute('width')),
        positions:[[bounds.left-2,y],[bounds.left-15,y],[bounds.left+bounds.width/2,y]] };
    })()`);
    assert.ok(blur.style.includes(blur.id));
    assert.ok(blur.grow > 1 && Math.abs(blur.radius[0] - 76200/1500000/2) < 1e-8 && Math.abs(blur.radius[1] - 76200/900000/2) < 1e-8);
    const screenshot = await loadImage(Buffer.from((await call('Page.captureScreenshot',{format:'png'})).data,'base64'));
    const [width,height] = await evaluate('[innerWidth,innerHeight]');
    const canvas = createCanvas(screenshot.width,screenshot.height);
    const paint = canvas.getContext('2d');
    paint.drawImage(screenshot,0,0);
    const [near,far,center] = blur.positions.map(([x,y]) => [...paint.getImageData(Math.floor(x * screenshot.width/width),
      Math.floor(y * screenshot.height/height),1,1).data]);
    const distance = (a,b) => a.slice(0,3).reduce((total,value,i) => total + Math.abs(value-b[i]),0);
    assert.ok(distance(near,far) > 4 && distance(near,center) > 8, JSON.stringify({blur,near,far,center}));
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
  await openOffice(aspectFixture, slide);
  const aspectPath = join(project, aspectFixture);
  const aspectBefore = unzipSync(readFileSync(aspectPath));
  const aspectDeck = (await live()).content.presentation;
  const priorTitle = aspectDeck.slides[0].elements.find(item => item.id === '2').text;
  assert.equal(typeof priorTitle, 'string');
  await singlePage();
  await fitPage();
  await verifyCanvasRatio(9_753_600, 7_315_200, 3);
  await goto(1);
  await shot('checklist-pptx-04-native-4x3-before');
  await editNative({ kind: 'presentation.replaceText', slideId: '256', search: priorTitle, replacement: 'Inspection in the source frame' });
  await until(() => evaluate(ui(shape(2)) + '?.textContent.includes("Inspection in the source frame")'), 'edited title paints on original canvas');
  await saveDocument();
  changedParts(aspectFixture, aspectBefore, ['ppt/slides/slide1.xml']);
  await reopenSavedOffice(aspectFixture, slide);
  await singlePage();
  await fitPage();
  await verifyCanvasRatio(9_753_600, 7_315_200, 3);
  await goto(1);
  await exists(shape(2), 'reopened title');
  assert.equal(await evaluate(ui(shape(2)) + '.textContent.trim()'), 'Inspection in the source frame');
  await shot('checklist-pptx-04-native-4x3-reopened');
  saveWitness(aspectFixture);
  await toggleMax(false);

  await openOffice(contourFixture, slide);
  await singlePage();
  await fitPage();
  await verifyCanvasRatio(12_192_000, 6_858_000, 2);
  await goto(1);
  await shot('checklist-pptx-43-native-16x9');
  passed('PPTX-R023');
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
  const pixelPositions = await evaluate('(() => { const area = ' + ui(page(1)) + '.getBoundingClientRect(); ' +
    'const point = (node, x, y) => { const r = node.getBoundingClientRect(); return [r.x + r.width * x, r.y + r.height * y] }; ' +
    'const ellipse = ' + ui(shape(14)) + ', rect = ' + ui(shape(15)) + ', shadow = ' + ui(shape(17)) +
    '; return [[area.x + area.width * .03, area.y + area.height * .83], point(ellipse,.06,.06), point(ellipse,.5,.5), ' +
    'point(rect,.06,.06), point(shadow,.5,1.10), point(shadow,.5,1.55)]; })()');
  const [paper, ellipseCorner, ellipseMiddle, rectCorner, shadowNear, shadowFar] = pixelPositions.map(([x,y]) =>
    [...painter.getImageData(Math.floor(x * image.width / dimensions[0]), Math.floor(y * image.height / dimensions[1]), 1, 1).data]);
  const difference = (left, right) => Math.max(...left.map((channel, index) => Math.abs(channel - right[index])));
  await shot('checklist-pptx-43-native-contour-before');
  assert.ok(blend.every((component,i) => Math.abs(component - rgba[i]) < 12), JSON.stringify({ rgba, blend, point }));
  assert.deepEqual(ellipseCorner, paper, 'pixels beyond the ellipse contour are clipped to the paper');
  assert.ok(difference(ellipseMiddle, paper) > 5 && difference(rectCorner, paper) > 5,
    JSON.stringify({ paper, ellipseMiddle, rectCorner }));
  assert.ok(difference(shadowNear, paper) > 9 && difference(shadowFar, paper) < 8,
    JSON.stringify({ paper, shadowNear, shadowFar }));
  await verifyTextAndEffects();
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
  await hit('select gradient shape', shape(5,1,true));
  await form('渐变填充', { 起始颜色: '#123456', 结束颜色: '#91e6b6', 渐变角度: 115 });
  await until(async () => (await liveShape('5')).fill.angle === 115, 'native gradient change is visible');
  await hit('select the patterned native shape', shape(6,1,true));
  await form('图案填充', { 图案: 'ltUpDiag', 前景色: '#603384', 背景色: '#fff2ed' });
  await hit('select the freeform outline', shape(4,1,true));
  await valueOf(ribbon('input[aria-label="形状轮廓"]:not(:disabled)'), '#3e5da5');
  await until(async () => (await liveShape('4')).line.color.toLowerCase() === '#3e5da5', 'the native freeform outline is updated');
  const imageShape = shape(14,1,true);
  await exists(imageShape, 'the picture-filled shape is available for editing');
  await hit('select the original picture-filled shape', imageShape);
  await exists(imageShape + '.office-active-object', 'the image-filled shape owns the current selection');
  await hit('show the selected shape format ribbon', ribbon('[role=tab][data-office-tab=shape]'));
  const fillControl = ribbon('input[aria-label="形状填充"]:not(:disabled)');
  await exists(fillControl, 'the selected shape has an enabled solid fill control');
  await valueOf(fillControl, '#2e8490');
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
  await singlePage();
  await fitPage();
  await verifyVector();
  await verifyPaint(['#123456','#91E6B6'], ['#603384','#FFF2ED']);
  assert.equal(await evaluate(ui(shapePath(14)) + '.style.fill.toLowerCase()'), 'rgb(46, 132, 144)');
  assert.equal(await evaluate(ui(shapePath(4)) + '.style.stroke.toLowerCase()'), 'rgb(62, 93, 165)');
  await shot('checklist-pptx-43-contour-paints-reopened');
  await verifyTextAndEffects();
  await shot('checklist-pptx-43-authoring-effects-text-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(savedPath, join(savedChecklistSamples, 'pptx-43-contours-and-fills-desktop-reopened.pptx'));
  }
  passed('PPTX-P133','PPTX-R028','PPTX-R029','PPTX-R030','PPTX-R031','PPTX-R032','PPTX-R043',
    'PPTX-E176','PPTX-E177','PPTX-E179','PPTX-E180');
  passed('PPTX-P117','PPTX-P118','PPTX-P122','PPTX-P123','PPTX-P127','PPTX-P131','PPTX-P132',
    'PPTX-P134','PPTX-P135','PPTX-P137','PPTX-P138','PPTX-P140','PPTX-P141','PPTX-P142','PPTX-P144','PPTX-P145',
    'PPTX-P146','PPTX-P147','PPTX-P148','PPTX-P149','PPTX-P150','PPTX-P151','PPTX-P152','PPTX-P153',
    'PPTX-P154','PPTX-P155','PPTX-P158','PPTX-P159','PPTX-P160','PPTX-P161','PPTX-P162','PPTX-P164','PPTX-P165','PPTX-P169','PPTX-P170');
  await toggleMax(false);

  await openOffice(tableFixture, slide);
  await singlePage();
  await fitPage();
  const merged = page(1) + ' td[data-slide-cell="6:cell:1:1"]';
  async function verifyMergedTable(expected) {
    await until(() => evaluate(ui(merged) + '?.textContent === ' + JSON.stringify(expected)), 'rendered merged table cell ' + expected);
    assert.deepEqual(await evaluate('[' + ui(merged) + '.rowSpan,' + ui(merged) + '.colSpan]'), [2,2]);
    assert.equal(await evaluate(ui(page(1) + ' td[data-slide-cell="6:cell:2:2"]') + ' === null'), true);
    assert.equal(await evaluate('getComputedStyle(' + ui(merged) + ').backgroundColor === "rgba(0, 0, 0, 0)"'), false);
    await exists(page(1) + ' [data-slide-table-border][stroke="#BA633A"]', 'authored table border');
    await exists(page(1) + ' [data-slide-table-border="v:3:1"][stroke="#256A91"]', 'shared edge uses the stronger authored border');
  }
  await verifyMergedTable('Pressure isolated');
  await shot('checklist-pptx-44-merged-table-rendering');
  const tableBefore = unzipSync(readFileSync(join(project, tableFixture)));
  const tableValue = 'Isolation reverified';
  await editNative({ kind: 'presentation.setTableCellText', slideId: '256', shapeId: '6', cellId: '6:cell:1:1',
    paragraphs: [{ runs: [{ text: tableValue }] }] });
  await verifyMergedTable(tableValue);
  await saveDocument();
  const tableSaved = changedParts(tableFixture, tableBefore, ['ppt/slides/slide1.xml']);
  assert.match(Buffer.from(tableSaved['ppt/slides/slide1.xml']).toString(), /<a:t>Isolation reverified<\/a:t>/u);
  await reopenSavedOffice(tableFixture, slide);
  await singlePage();
  await fitPage();
  await verifyMergedTable(tableValue);
  await shot('checklist-pptx-44-merged-table-reopened');
  saveWitness(tableFixture);
  passed('PPTX-R042');
  await toggleMax(false);

  await openOffice(chartFixture, slide);
  await goto(2);
  const chart = page(2) + ' canvas.office-chart';
  const plotted = () => evaluate(`(() => {
    const canvas = ${ui(chart)};
    if (!canvas || canvas.getBoundingClientRect().width < 100) return null;
    const data = canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
    const colors = new Set();
    for (let p=0;p<data.length;p+=4) {
      if (data[p+3] > 32 && Math.max(data[p], data[p+1], data[p+2]) - Math.min(data[p], data[p+1], data[p+2]) > 40) {
        colors.add([data[p],data[p+1],data[p+2]].join(','));
      }
    }
    return colors.size > 1 ? canvas.toDataURL() : null;
  })()`);
  const chartValues = async () => (await live()).content.presentation.slides[1].elements.find(shape =>
    shape.type === 'chart').series.map(series => series.values);
  const cachedPlot = await until(plotted, 'cached native chart renders to a visible canvas');
  assert.deepEqual(await chartValues(), [[42,39,52],[35,35,35]]);
  await shot('checklist-pptx-33-cached-series-rendering');
  const chartBefore = unzipSync(readFileSync(join(project, chartFixture)));
  const changedValues = [[63,39,52],[35,35,35]];
  await editNative({ kind: 'presentation.setChartData', slideId: '257', shapeId: '6',
    series: changedValues.map((values, index) => ({ index, values })) });
  await hit('show revised chart slide', '.office-nav [data-slide-number="2"]');
  await exists(page(2), 'edited chart slide is visible');
  const revisedPlot = await until(async () => {
    const current = await plotted();
    return current && current !== cachedPlot && current;
  }, 'updated cached chart values produce a different plot');
  assert.deepEqual(await chartValues(), changedValues);
  await saveDocument();
  const embeddedWorkbook = 'ppt/embeddings/Microsoft_Excel_Sheet1.xlsx';
  const chartSaved = changedParts(chartFixture, chartBefore, ['ppt/charts/chart1.xml', embeddedWorkbook]);
  assert.match(Buffer.from(chartSaved['ppt/charts/chart1.xml']).toString(), /<c:pt idx="0"><c:v>63<\/c:v><\/c:pt>/u);
  const workbook = unzipSync(chartSaved[embeddedWorkbook]);
  assert.match(Buffer.from(workbook['xl/worksheets/sheet1.xml']).toString(), /<c r="B2"[^>]*><v>63<\/v><\/c>/u);
  await reopenSavedOffice(chartFixture, slide);
  await goto(2);
  assert.deepEqual(await chartValues(), changedValues);
  assert.equal(await until(plotted, 'reopened cached chart is visible'), revisedPlot);
  await shot('checklist-pptx-33-cached-series-reopened');
  saveWitness(chartFixture);
  passed('PPTX-R044');
  await toggleMax(false);
}
