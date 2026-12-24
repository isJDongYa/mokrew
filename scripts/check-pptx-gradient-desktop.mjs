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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const nativeModes = 'regressions/gradient-render/r033-native-gradient-modes.pptx';
const existingShapes = 'pptx-43-native-contours-and-fills.pptx';
const existingIcons = 'regressions/pptx-90-icon-paint-and-shared-vector-resources.pptx';
export const pptxGradientFixtures = [nativeModes, existingShapes, existingIcons];
const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const shape = id => page + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
const control = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const edit = control('编辑') + '.document-mode';
const form = '.form-popover form';
const ribbon = '.document-ribbon:not([hidden])';
const shapeTab = ribbon + ' [role=tab][data-office-tab="shape"]';
const startingColor = [216, 32, 41];
const updatedColor = [196, 64, 161];
const middle = [25, 160, 93];
const end = [40, 73, 211];
const expectedBackground = [251, 251, 246];

const serializable = value => JSON.parse(JSON.stringify(value, (key, item) =>
  key === 'color' && typeof item === 'string' && item.startsWith('#') ? item.toUpperCase() : item));
const bounded = value => Math.max(0, Math.min(1, value));
function mix(start, finish, weight) {
  return start.map((value, index) => value * (1 - weight) + finish[index] * weight);
}
function colorAt(offset, start = startingColor) {
  const weight = bounded(2 * offset);
  const second = bounded(2 * offset - 1);
  const color = mix(mix(start, middle, weight), end, second);
  const opacity = (1 - .48 * weight) * (1 - second) + second;
  return mix(expectedBackground, color, opacity).map(Math.round);
}
function assertColor(actual, expected, label, tolerance = 8) {
  assert.ok(expected.every((value, index) => Math.abs(value - actual[index]) <= tolerance),
    label + ' ' + JSON.stringify({ expected, actual, tolerance }));
}

const width = 3220000, height = 1560000;
const tileProbes = [[.085, .15], [.91, .15], [.085, .86], [.91, .86], [.58, .59]];
const probes = {
  10: [[.29, .42, 0], [.70, .43, .5], [.70, .775, Math.hypot(.5, .5)], [.94, .92, 1]],
  11: [[.29, .42, 0], [.70, .43, .5], [.70, .775, .5], [.94, .92, .90]],
  12: [[.5, .5, 0], [.28, .5, .88], [.5, .94, .88], [.5, .13, .74], [.12, .16, null]],
  13: tileProbes.map(([x, y]) => [x, y, ((x >= .5 ? 2 - 2 * x : 2 * x) * width + (2 * y % 1) * height) / (width + height)]),
  14: tileProbes.map(([x, y]) => [x, y, ((2 * x % 1) * width + (y >= .5 ? 2 - 2 * y : 2 * y) * height) / (width + height)]),
  15: tileProbes.map(([x, y]) => [x, y, ((x >= .5 ? 2 - 2 * x : 2 * x) * width + (y >= .5 ? 2 - 2 * y : 2 * y) * height) / (width + height)]),
  16: [[.22, .28, .28], [.75, .28, .28], [.22, .76, .76]],
  17: [[.22, .28, .22], [.75, .28, .75], [.22, .76, .22]],
  18: [[.82, .18], [.18, .82], [.5, .5]].map(([x, y]) => [x, y, (x * width ** 2 + y * height ** 2) / (width ** 2 + height ** 2)]),
};

export async function checkPptxGradientDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until, waitForForm } = context;
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const snapshot = async () => host.runtime.dispatch('document.preview', { id: await activeDocument() });
  const activeSlide = async () => (await snapshot()).content.presentation.slides[0];
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const repaint = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const read = fixture => readFileSync(join(project, basename(fixture)));
  const saved = fixture => {
    if (savedChecklistSamples) copyFileSync(join(project, basename(fixture)), join(savedChecklistSamples, basename(fixture)));
  };
  const enterEdit = async () => {
    await hit('enter PPTX editing', edit);
    await until(async () => (await status()).mode === 'edit', 'selected presentation is editable');
  };
  async function capture(label, samples) {
    const mapped = await until(() => evaluate(`(() => {
      const slide = ${ui(page)};
      const area = slide?.getBoundingClientRect();
      if (!area?.width) return;
      const sample = points => points.map(([x, y]) => [area.left + x * area.width, area.top + y * area.height]);
      const output = Object.fromEntries(Object.entries(${JSON.stringify(samples)}).map(([key, values]) => {
        const object = slide.querySelector('[data-slide-text-object="slide:' + key + '"] > .office-slide-geometry');
        const box = object?.getBoundingClientRect();
        if (!box?.width || !object.querySelector('defs > :is(linearGradient, pattern)')) return [key, null];
        return [key, values.map(([x, y]) => [box.left + x * box.width, box.top + y * box.height])];
      }));
      if (Object.values(output).some(points => points === null)) return;
      if (Object.values(output).flat().some(([x, y]) => x < 2 || x > innerWidth - 2 || y < 2 || y > innerHeight - 2)) return;
      return { paper: sample([[.015,.02]])[0], output, viewport: [innerWidth, innerHeight] };
    })()`), label + ' visible and mounted');
    await evaluate(`Promise.all(Array.from(${ui(page)}.querySelectorAll('pattern image[href^="data:image/png"]')).map(element => {
      const image = new Image();
      image.src = element.getAttribute('href');
      return image.decode();
    })).then(() => true)`);
    await repaint();
    const { data } = await call('Page.captureScreenshot', { format: 'png', fromSurface: true, captureBeyondViewport: false });
    const image = await loadImage(Buffer.from(data, 'base64'));
    const context = createCanvas(image.width, image.height).getContext('2d');
    context.drawImage(image, 0, 0);
    const pixel = ([clientX, clientY]) => {
      const x = Math.floor(clientX * image.width / mapped.viewport[0]);
      const y = Math.floor(clientY * image.height / mapped.viewport[1]);
      const data = context.getImageData(x - 1, y - 1, 3, 3).data;
      return [0, 1, 2].map(i => Math.round(Array.from({ length: 9 }, (_, pixel) => data[pixel * 4 + i])
        .reduce((total, channel) => total + channel, 0) / 9));
    };
    const output = Object.fromEntries(Object.entries(mapped.output).map(([key, points]) => [key, points.map(pixel)]));
    return { paper: pixel(mapped.paper), values: output };
  }
  async function verifyModes(label, changed = []) {
    const captured = await until(async () => {
      const sampled = await capture(label, probes);
      return ['10', '11', '12'].every(id => sampled.values[id][0][1] < 95) ? sampled : undefined;
    }, label + ' displayed the decoded path paint');
    assertColor(captured.paper, expectedBackground, label + ' source paper', 4);
    for (const [id, points] of Object.entries(probes)) for (const [index, [x, y, offset]] of points.entries()) {
      const expected = offset === null ? expectedBackground : colorAt(offset, changed.includes(id) ? updatedColor : startingColor);
      assertColor(captured.values[id][index], expected, label + ' shape ' + id + ' @ ' + x + ',' + y);
    }
    return captured;
  }
  async function verifyShape(label) {
    const captured = await until(async () => {
      const sampled = await capture(label, { 5: [[.18,.18], [.45,.45], [.80,.80]] });
      const { 5: pixels } = sampled.values;
      return pixels[2][0] - pixels[0][0] > 40 ? sampled : undefined;
    }, label + ' painted distinct endpoints');
    const { 5: pixels } = captured.values;
    const expected = mix(captured.paper, [101,188,173], .65).map(Math.round);
    assertColor(pixels[1], expected, label + ' native linear mid-stop alpha');
    return captured;
  }
  function preservedParts(before, after, slides) {
    const source = unzipSync(before), compiled = unzipSync(after);
    assert.deepEqual(Object.keys(source).sort(), Object.keys(compiled).sort());
    assert.deepEqual(Object.keys(source).filter(part => !Buffer.from(source[part]).equals(compiled[part])).sort(), slides);
  }
  async function schema(fixture, bytes) {
    const session = createPptxDocumentSession(basename(fixture), bytes);
    try {
      const { checkedParts, invalidParts, issues } = await session.validateSchema({});
      assert.ok(checkedParts > 0);
      assert.equal(invalidParts, 0, JSON.stringify(issues));
      return checkedParts;
    } finally { session.close(); }
  }
  async function independentNativeName(id, newName) {
    const slide = await activeSlide();
    const document = await status();
    const update = await host.runtime.dispatch('document.command', { id: await activeDocument(), revision: document.revision,
      command: { kind: 'presentation.setShapeName', slideId: slide.id, shapeId: id, name: newName } });
    assert.equal(update.revision, document.revision + 1);
  }

  await resize(1690, 1035);
  await openOffice(basename(nativeModes), page);
  const originalModes = read(nativeModes);
  const sourceSchema = await schema(nativeModes, originalModes);
  const firstModel = await activeSlide();
  const currentShape = (slide, id) => slide.elements.find(element => element.id === id);
  const actualFill = (slide, id) => currentShape(slide, id).fill;
  const modes = [ ['10', 'circle'], ['11', 'rect'], ['12', 'shape'] ];
  for (const [id, mode] of modes) assert.equal(actualFill(firstModel, id).path.type, mode);
  assert.deepEqual(actualFill(firstModel, '10').path.bounds, { l: 20, t: 30, r: 60, b: 45 });
  for (const [id, flip] of [['13','x'], ['14','y'], ['15','xy']]) {
    assert.equal(actualFill(firstModel, id).flip, flip);
    assert.deepEqual(actualFill(firstModel, id).tileBounds, { l: 0, t: 0, r: 50, b: 50 });
  }
  assert.equal(actualFill(firstModel, '16').rotateWithShape, true);
  assert.equal(actualFill(firstModel, '17').rotateWithShape, false);
  assert.equal(actualFill(firstModel, '18').scaled, true);

  const before = await verifyModes('authored native gradients');
  await shot('checklist-pptx-r033-native-source');
  await enterEdit();
  const changeGradient = async id => {
    await until(async () => {
      try { await mouseClick(shape(id) + '[data-slide-shape]'); return true; }
      catch { return false; }
    }, 'select the authored gradient shape ' + id);
    await hit('open shape-formatting controls', shapeTab);
    let button = ribbon + ' ' + control('渐变填充');
    if (!await evaluate('Boolean(' + ui(button) + '?.getClientRects().length)')) {
      await hit('open condensed shape styles', '[aria-label="形状样式"].office-group-trigger');
      button = '.office-group-popup ' + control('渐变填充');
    }
    await hit('open authored gradient controls', button);
    await until(() => evaluate('Boolean(' + ui(form) + ')'), 'open gradient stop color form');
    await evaluate(`(() => {
      const form = ${ui(form)};
      form.querySelector('[aria-label="起始颜色"]').value = '#c440a1';
      form.requestSubmit();
    })()`);
    await until(async () => actualFill(await activeSlide(), id).stops[0].color.toUpperCase() === '#C440A1',
      'working AST carries the updated stop ' + id);
    await waitForForm();
  };
  await changeGradient('10');
  await changeGradient('13');
  const staged = await activeSlide();
  for (const id of ['10', '13']) {
    const oldFill = actualFill(firstModel, id), newFill = actualFill(staged, id);
    const { stops: priorStops, ...previousGeometry } = oldFill;
    const { stops: newStops, ...nextGeometry } = newFill;
    assert.deepEqual(serializable(nextGeometry), serializable(previousGeometry));
    assert.deepEqual(serializable(newStops.slice(1)), serializable(priorStops.slice(1)));
  }
  assert.deepEqual(read(nativeModes), originalModes);
  const live = await verifyModes('working native AST gradient pixels', ['10','13']);
  await shot('checklist-pptx-r033-native-live');
  await saveDocument();
  const serializedModes = read(nativeModes);
  preservedParts(originalModes, serializedModes, [firstModel.partPath]);
  const savedSchema = await schema(nativeModes, serializedModes);
  saved(nativeModes);
  await reopenSavedOffice(basename(nativeModes), page);
  const reopened = await activeSlide();
  for (const element of staged.elements) assert.deepEqual(serializable(actualFill(reopened, element.id)), serializable(element.fill));
  const cold = await verifyModes('cold reopened native gradients', ['10','13']);
  await shot('checklist-pptx-r033-native-cold');
  await toggleMax(false);

  await openOffice(basename(existingShapes), page);
  const firstShape = await verifyShape('existing case #43');
  const originalShapes = read(existingShapes);
  await enterEdit();
  await independentNativeName('5', 'Flow gradient verified');
  await saveDocument();
  preservedParts(originalShapes, read(existingShapes), ['ppt/slides/slide1.xml']);
  saved(existingShapes);
  await reopenSavedOffice(basename(existingShapes), page);
  assert.equal(currentShape(await activeSlide(), '5').name, 'Flow gradient verified');
  const coldShape = await verifyShape('cold reopened case #43');
  await shot('checklist-pptx-r033-existing-shape-cold');
  await toggleMax(false);

  const iconBytes = () => read(existingIcons);
  async function verifyIcon(label) {
    const slide = await activeSlide();
    const icon = slide.elements.find(element => element.type === 'image' && ['Working gate icon', 'Working gate icon verified'].includes(element.name));
    assert.ok(icon?.pictureSources?.vector?.resourceId, label + ' authored SVG picture');
    const selector = shape(icon.id) + ' .slide-picture-frame > img';
    const painted = await until(() => evaluate(`(() => {
      const image = ${ui(selector)};
      if (!image?.complete || !image.naturalWidth) return;
      const mime = /^data:([^;,]+)/u.exec(image.currentSrc)?.[1];
      if (!mime) return;
      const plane = document.createElement('canvas');
      plane.width = 288;
      plane.height = 176;
      const sample = plane.getContext('2d', { willReadFrequently: true });
      sample.drawImage(image, 0, 0, 288, 176);
      return { mime, base64: image.currentSrc.split(',')[1],
        pixels: [50,105,177].map(x => [...sample.getImageData(x,67,1,1).data]) };
    })()`), label + ' active SVG resource is decoded');
    assert.equal(painted.mime, 'image/svg+xml', label);
    const caseColor = [233, 221, 200];
    for (const [index, x] of [50, 105, 177].entries()) {
      const position = (x + .5 - 31) / 164;
      const first = bounded(position / .45), second = bounded((position - .45) / .55);
      const opacity = 1 - .1 * first * (1 - second);
      const gradientColor = mix(mix([37, 74, 102], [67, 157, 145], first), [242, 188, 96], second);
      assertColor(painted.pixels[index], [...mix(caseColor, gradientColor, opacity), 255],
        label + ' original gradient composited over case at ' + x, 5);
    }
    const source = icon.pictureSources.vector.resourceId;
    const activeSvg = Buffer.from(painted.base64, 'base64');
    assert.deepEqual(activeSvg, Buffer.from(unzipSync(iconBytes())[source]), label + ' original SVG resource bytes');
    return { mime: painted.mime, pixels: painted.pixels, iconId: icon.id, source,
      sha256: createHash('sha256').update(activeSvg).digest('hex') };
  }
  await openOffice(basename(existingIcons), page);
  const originalIcon = iconBytes();
  const icon = await verifyIcon('existing case #90');
  await enterEdit();
  await independentNativeName(icon.iconId, 'Working gate icon verified');
  await saveDocument();
  const savedIcon = iconBytes();
  preservedParts(originalIcon, savedIcon, ['ppt/slides/slide1.xml']);
  assert.deepEqual(unzipSync(originalIcon)[icon.source], unzipSync(savedIcon)[icon.source]);
  saved(existingIcons);
  await reopenSavedOffice(basename(existingIcons), page);
  assert.equal(currentShape(await activeSlide(), icon.iconId).name, 'Working gate icon verified');
  const coldIcon = await verifyIcon('cold reopened case #90');
  assert.deepEqual(coldIcon, icon);
  await shot('checklist-pptx-r033-svg-icon-cold');
  await toggleMax(false);

  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'r033-gradient-pixels.json'), JSON.stringify({
      probes, before, live, cold, shape43: { before: firstShape, cold: coldShape }, icon: { before: icon, cold: coldIcon },
      nativeSchema: { source: sourceSchema, saved: savedSchema }, changedPart: firstModel.partPath,
    }, null, 2) + '\n');
  }
  passed('PPTX-R033');
}
