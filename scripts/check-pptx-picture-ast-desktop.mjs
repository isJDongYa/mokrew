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
import { installed as installedModule } from './document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

export const pptxPictureAstFixtures = ['regressions/pptx-88-picture-anchors-and-shared-assets.pptx'];
export const pptxPictureResourcesFixtures = ['pptx-25-picture-sources-and-vector-graphics.pptx', 'pptx-25-replacement-route.svg'];

export async function checkPptxPicturesDesktop({ activeDocument, call, evaluate, hit, host, mouseClick,
  mousePoint, openOffice, passed, pathPicker, pickerAddress, pickerButton, pickerRow, project, reopenSavedOffice, resize,
  saveDocument, shot, toggleMax, ui, until, valueOf, waitForFolder, waitForForm }) {
  const name = basename(pptxPictureAstFixtures[0]);
  const pictureFile = 'replacement-pressure-diagram.png';
  const authoredArchive = unzipSync(readFileSync(join(project, name)));
  writeFileSync(join(project, pictureFile), authoredArchive['ppt/media/image5.png']);
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const node = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
  const image = (page, id) => node(page, id) + ' .slide-picture-frame > img';
  const action = label => hit(label, 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
  await until(() => evaluate(`Boolean(${ui('.file-row[aria-label="' + name + '"]')})`), 'PPTX picture fixture with shared assets is listed');
  await openOffice(name, paper(1));
  const documentId = await activeDocument();
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
  const picture = async (page, name) => (await deck()).slides[page - 1].elements.find(item => item.name === name);
  const installed = await picture(1, 'Gauge original');
  const spare = await picture(1, 'Gauge spare');
  const locked = await picture(1, 'Gauge locked');
  const original = readFileSync(join(project, name));
  const fullImage = (page, id, width) => evaluate(`Boolean(${ui(image(page, id))}?.naturalWidth === ${width})`);
  await resize(1660, 1000);
  await until(() => fullImage(1, installed.id, 576), 'reader paints the authored original image');
  assert.deepEqual(authoredArchive[installed.resourceId], authoredArchive['ppt/media/image.png']);
  await action('编辑');
  const selectPage = page => hit('select slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
  const chooseImage = async caption => {
    await action(caption);
    await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'PNG picker opens');
    await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
    await waitForFolder(project);
    const row = pickerRow(join(project, pictureFile));
    await until(() => evaluate(`Boolean(${row})`), 'file selector lists the test1 image extracted from the sample');
    await evaluate(`${row}.click(); ${pickerButton('确认')}.click()`);
    await until(() => evaluate(`!${pathPicker}`), 'selected image loads into the presentation');
  };
  const submit = async (caption, values) => {
    await action(caption);
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
        const field = [...form.elements].find(field => field.getAttribute('aria-label') === label);
        if (!field) throw new Error('Missing picture form field: ' + label);
        field.value = value;
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  await selectPage(2);
  await tab('插入');
  await chooseImage('图片');
  await until(async () => {
    const inserted = await picture(2, pictureFile);
    return inserted?.type === 'image' && Math.abs(inserted.bounds.width / inserted.bounds.height - 1.5) < .001
      && await fullImage(2, inserted.id, 540);
  }, 'insertion fits and embeds the original aspect ratio in the visible slide');
  passed('PPTX-E187');

  await selectPage(1);
  await mouseClick(node(1, installed.id));
  await tab('图片工具');
  await chooseImage('替换图片');
  await until(async () => {
    const ready = await picture(1, 'Gauge original');
    return ready.resourceId !== installed.resourceId && await fullImage(1, ready.id, 540) && await fullImage(1, spare.id, 576);
  }, 'shared resource replacement changes only the chosen image on the canvas');
  const replaced = await picture(1, 'Gauge original');
  for (const key of ['id', 'bounds', 'crop', 'rotation', 'flipHorizontal', 'title', 'description', 'clickAction']) {
    assert.deepEqual(replaced[key], installed[key], 'image replacement preserves ' + key);
  }
  passed('PPTX-E189');
  await submit('裁剪', { '左 (%)': '22', '上 (%)': '12.75', '右 (%)': '10', '下 (%)': '4' });
  await until(async () => (await picture(1, 'Gauge original')).crop.top === 12.75 && await evaluate(`(() => {
    const picture = ${ui(image(1, installed.id))};
    return Number.parseFloat(picture.style.width) > 146 && Number.parseFloat(picture.style.left) < -32
      && getComputedStyle(picture.parentElement).overflow === 'hidden';
  })()`), 'native crop percentages shift and clip the actual image inside its anchor');
  passed('PPTX-E190');

  await submit('图片边框', { '边框颜色': '#8a3260', '边框宽度（pt）': '5.25', '线型': 'dash' });
  const outline = node(1, installed.id) + ' .slide-picture-outline';
  await until(async () => (await picture(1, 'Gauge original')).line?.width === 5.25 && await evaluate(`(() => {
    const node = ${ui(outline)};
    const css = getComputedStyle(node);
    return css.borderTopStyle === 'dashed' && css.borderTopColor === 'rgb(138, 50, 96)' && parseFloat(css.borderTopWidth) > 3;
  })()`), 'the native picture border paints its color, geometric thickness and dashed style');
  passed('PPTX-E197');
  await submit('图片透明度', { '透明度 (%)': '37.5' });
  await until(async () => (await picture(1, 'Gauge original')).transparency === 37.5 && await evaluate(`
    getComputedStyle(${ui(image(1, installed.id))}).opacity === '0.625' && getComputedStyle(${ui(outline)}).opacity === '1'`),
  'native opacity changes the image while its border stays solid');
  passed('PPTX-E198');

  const at = await mousePoint(node(1, spare.id));
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1, modifiers: 8 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount: 1, modifiers: 8 });
  await tab('图片工具');
  await submit('批量裁剪', { '左 (%)': '28', '上 (%)': '6', '右 (%)': '14', '下 (%)': '5' });
  await until(async () => {
    const [a, b, c] = await Promise.all(['Gauge original', 'Gauge spare', 'Gauge locked'].map(name => picture(1, name)));
    return a.crop.left === 28 && b.crop.left === 28 && c.crop.left === 0 && await evaluate(`
      Number.parseFloat(${ui(image(1, a.id))}.style.width) > 171 && Number.parseFloat(${ui(image(1, b.id))}.style.width) > 171
      && ${ui(image(1, locked.id))}.style.width === '100%'`);
  }, 'only the two selected image frames receive the batch crop');
  passed('PPTX-E191');
  await saveDocument();
  const saved = readFileSync(join(project, name));
  const zip = unzipSync(saved);
  const slideXml = Buffer.from(zip['ppt/slides/slide1.xml']).toString();
  assert.equal([...slideXml.matchAll(/<a:srcRect\b[^>]*l="28000"/gu)].length, 2);
  assert.match(slideXml, /<a:alphaModFix\b[^>]*amt="62500"/u);
  assert.match(slideXml, /<a:ln\b[^>]*w="66675"/u);
  assert.deepEqual(zip['ppt/media/image.png'], unzipSync(original)['ppt/media/image.png']);
  if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-88-desktop-saved.pptx'), saved);
  await shot('checklist-pptx-picture-editing');
  const inserted = await picture(2, pictureFile);
  await reopenSavedOffice(name, paper(1));
  await until(async () => await fullImage(1, installed.id, 540) && await fullImage(1, spare.id, 576), 'cold reader preserves both distinct image resources');
  assert.equal(await evaluate(`getComputedStyle(${ui(outline)}).borderTopColor`), 'rgb(138, 50, 96)');
  assert.equal(await evaluate(`getComputedStyle(${ui(image(1, installed.id))}).opacity`), '0.625');
  await valueOf('.slide-picker', '2');
  await until(() => fullImage(2, inserted.id, 540), 'the inserted image paints after cold open');
  passed('PPTX-P171');
  await shot('checklist-pptx-picture-editing-cold');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkPptxPictureResourcesDesktop({ activeDocument, call, evaluate, hit, host,
  mediaFixture, mousePoint, openOffice, passed, pathPicker, pickerAddress, pickerRow, project, reopenSavedOffice,
  resize, saveDocument, shot, toggleMax, ui, until, valueOf, waitForFolder }) {
  const name = 'pptx-25-picture-sources-and-vector-graphics.pptx';
  const svg = 'pptx-25-replacement-route.svg';
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const node = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
  const image = (page, id) => node(page, id) + ' .slide-picture-frame > img';
  const action = label => hit(label, 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
  const measure = (selector, axis) => evaluate(`${ui(selector)}?.getBoundingClientRect().${axis}`);
  await resize(1660, 1000);
  await until(() => evaluate(`Boolean(${ui('.file-row[aria-label="' + name + '"]')})`), 'PPTX picture resources sample is listed');
  await openOffice(name, paper(1));
  const documentId = await activeDocument();
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
  const picture = async (page, name) => (await deck()).slides[page - 1].elements.find(item => item.name === name);
  const north = await picture(1, 'North marker');
  const cached = await picture(1, 'Cached supplier image');
  const missing = await picture(1, 'Pending supplier image');
  const ellipse = await picture(1, 'Status seal');
  const photo = await picture(2, 'Rendition plate');
  const peer = await picture(2, 'Repeated north marker');
  const svgLink = await picture(2, 'Linked SVG proof');
  const title = await picture(1, 'Title');
  const raster = async (page, id, mime) => until(() => evaluate(`(() => {
    const bitmap = ${ui(image(page,id))};
    return bitmap?.complete && bitmap.naturalWidth > 0 && bitmap.src.startsWith(${JSON.stringify('data:' + mime)});
  })()`), 'the expected ' + mime + ' image paints for ' + id);
  await raster(1, north.id, 'image/svg+xml');
  await raster(1, cached.id, 'image/png');
  assert.equal(await evaluate(`${ui(image(1,cached.id))}.title`), 'https://example.com/pump/record-17.png');
  const placeholder = node(1, missing.id) + ' .office-slide-thumbnail-media';
  await until(() => evaluate(`${ui(placeholder)}?.textContent === "链接图片"`), 'a linked-only image shows its readable placeholder');
  assert.equal(await evaluate(`${ui(placeholder)}.title`), '../supplier/awaiting-proof.png');
  assert.equal(await evaluate('performance.getEntriesByType("resource").some(item => /example\\.com\\/pump/u.test(item.name))'), false);
  passed('PPTX-P172');
  await valueOf('.slide-picker', '2');
  await raster(2, peer.id, 'image/svg+xml');
  await raster(2, svgLink.id, 'image/png');
  passed('PPTX-P173');
  await valueOf('.slide-picker', '1');
  await action('编辑');
  const selectPage = page => hit('select slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
  const select = async (page, item, ribbon) => {
    const selector = node(page, item.id) + '[data-slide-shape]';
    await until(() => evaluate(`Boolean(${ui(selector)})`), 'the object is selectable on the active page');
    await evaluate(`${ui(selector)}.scrollIntoView({block:'nearest',inline:'nearest'})`);
    const point = await until(() => mousePoint(selector), 'the selected picture is hit-testable after layout');
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
    await tab(ribbon);
  };
  await evaluate(`(() => {
    const click = HTMLAnchorElement.prototype.click;
    const createObjectURL = URL.createObjectURL;
    const captured = new Map();
    window._slideDownloads = [];
    URL.createObjectURL = function(blob) {
      const url = createObjectURL.call(URL, blob);
      if (blob.type.startsWith('image/')) captured.set(url, blob);
      return url;
    };
    HTMLAnchorElement.prototype.click = function() {
      const blob = captured.get(this.href);
      if (!blob || !this.download) return click.call(this);
      window._slideDownloads.push({ name: this.download, mime: blob.type, blob });
    };
    window._restoreSlideDownloads = () => { URL.createObjectURL = createObjectURL; HTMLAnchorElement.prototype.click = click };
  })()`);
  const download = async (label, index, filename) => {
    await action(label);
    await until(() => evaluate(`window._slideDownloads[${index}]?.name === ${JSON.stringify(filename)}`),
      'the object command downloads ' + filename);
  };
  const exported = index => evaluate(`(async () => {
    const item = window._slideDownloads[${index}];
    const bmp = await createImageBitmap(item.blob);
    const canvas = document.createElement('canvas');
    canvas.width = bmp.width;
    canvas.height = bmp.height;
    const context = canvas.getContext('2d', { willReadFrequently: true });
    context.drawImage(bmp,0,0);
    const rgba = (x,y) => Array.from(context.getImageData(x,y,1,1).data);
    const dark = context.getImageData(0,0,bmp.width,bmp.height).data.filter(
      (value,index,bytes) => index%4 === 0 && value < 80 && bytes[index+3] > 128).length;
    return { width:bmp.width, height:bmp.height, center:rgba(Math.floor(bmp.width/2),Math.floor(bmp.height/2)), edge:rgba(0,0), dark,
      left:rgba(Math.round(bmp.width*.20), Math.round(bmp.height*.28)) };
  })()`);
  await select(1, north, '图片工具');
  await raster(1, north.id, 'image/svg+xml');
  await download('下载图片源文件', 0, 'North marker.svg');
  assert.match(await evaluate('window._slideDownloads[0].blob.text()'), /width="240" height="120"/u);
  await tab('对象格式');
  await download('导出选中对象图片', 1, 'North marker.png');
  const picturePng = await exported(1);
  assert.ok(picturePng.width > 150 && picturePng.height > 90);
  assert.ok(picturePng.left[1] >= 100 && picturePng.left[1] <= 130 && picturePng.left[2] < 125, JSON.stringify(picturePng));
  assert.ok(picturePng.width / picturePng.height < 1.9, 'the PNG uses the cropped 350 × 195 object only');
  await select(1, ellipse, '绘图工具');
  await download('导出选中对象图片', 2, 'Status seal.png');
  const ellipsePng = await exported(2);
  assert.ok(Math.abs(ellipsePng.width / ellipsePng.height - 1) < .04);
  assert.deepEqual(ellipsePng.center, [223,171,80,255]);
  assert.equal(ellipsePng.edge[3], 0, 'outside the ellipse remains transparent');
  await select(1, title, '绘图工具');
  await download('导出选中对象图片', 3, 'Title.png');
  const titlePng = await exported(3);
  assert.ok(titlePng.dark > 100, 'native text is painted in the exported object');
  await evaluate('window._restoreSlideDownloads()');
  passed('PPTX-E200');

  await select(1, north, '图片工具');
  const prior = await measure(node(1, north.id), 'width');
  await action('还原原始尺寸');
  await until(async () => (await picture(1, north.name)).bounds.width === 2286000 && (await measure(node(1,north.id), 'width')) < prior * .80,
    'restoring SVG size updates both native xfrm and canvas');
  assert.deepEqual((await picture(1,north.name)).crop, north.crop);
  await selectPage(2);
  await select(2, photo, '图片工具');
  await action('还原原始尺寸');
  await until(async () => (await picture(2, photo.name)).bounds.width === photo.naturalSize.width, 'restore uses the photo layer DPI');
  passed('PPTX-E199');

  await select(2, peer, '图片工具');
  assert.equal(await evaluate(`${ui('button[aria-label="还原原始尺寸"]')}?.disabled`), true, 'an authored aspect lock prevents changing its ratio');
  const chooseVector = async label => {
    await action(label);
    await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'SVG picker opens');
    await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
    await waitForFolder(project);
    const row = pickerRow(join(project, svg));
    await until(() => evaluate('Boolean(' + row + ')'), 'picker lists the test1 SVG file');
    await evaluate(`${row}.click(); ${pathPicker}.querySelector('.path-picker-accept').click()`);
    await until(() => evaluate('!' + pathPicker), 'SVG chosen and native transaction completed');
  };
  await selectPage(1);
  await select(1, north, '图片工具');
  await chooseVector('替换矢量图形');
  await until(async () => (await picture(1, north.name))?.pictureSources.vector.resourceId !== north.pictureSources.vector.resourceId,
    'the same graphic has the replacement asset');
  assert.deepEqual((await picture(1,north.name)).crop, north.crop);
  passed('PPTX-E202');
  await tab('插入');
  await chooseVector('矢量图形');
  const inserted = await until(() => picture(1, svg), 'the newly inserted native vector object appears');
  await raster(1, inserted.id, 'image/svg+xml');
  const savedSvg = readFileSync(join(project, svg));
  await saveDocument();
  const saved = readFileSync(join(project, name));
  const zip = unzipSync(saved);
  for (const edited of [await picture(1, north.name), inserted]) {
    assert.deepEqual(Buffer.from(zip[edited.pictureSources.vector.resourceId]), savedSvg);
    const png = await loadImage(Buffer.from(zip[edited.pictureSources.fallbackResourceId]));
    const canvas = createCanvas(1, 1);
    const context = canvas.getContext('2d');
    context.drawImage(png, 30, 30, 1, 1, 0, 0, 1, 1);
    assert.deepEqual([...context.getImageData(0, 0, 1, 1).data], [112,70,136,255]);
  }
  assert.deepEqual((await picture(2,peer.name)).pictureSources, peer.pictureSources);
  const packedOriginal = unzipSync(readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pptx', name)));
  for (const part of [peer.resourceId, peer.pictureSources.vector.resourceId, photo.pictureSources.original.resourceId]) {
    assert.deepEqual(zip[part], packedOriginal[part]);
  }
  assert.match(Buffer.from(zip['ppt/slides/_rels/slide1.xml.rels']).toString(), /TargetMode="External"/u);
  assert.match(Buffer.from(zip['ppt/slides/slide2.xml']).toString(), /<a14:imgLayer r:embed="rIdOriginalBitmap">/u);
  passed('PPTX-P177', 'PPTX-E201');
  if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-25-desktop-saved.pptx'), saved);
  await shot('checklist-pptx-picture-resources');
  await reopenSavedOffice(name, paper(1));
  await raster(1, north.id, 'image/svg+xml');
  await raster(1, inserted.id, 'image/svg+xml');
  await raster(1, cached.id, 'image/png');
  await valueOf('.slide-picker', '2');
  await raster(2, peer.id, 'image/svg+xml');
  await raster(2, photo.id, 'image/png');
  await shot('checklist-pptx-picture-resources-cold');
  await toggleMax(false);
  await resize(1280, 900);
}

export const pptxPictureAppearanceFixtures = ['pptx-24-picture-colour-and-luminance.pptx'];

export async function checkPptxPictureAppearanceDesktop({ activeDocument, evaluate, hit, host, mouseClick,
  openOffice, passed, project, reopenSavedOffice, resize, saveDocument, shot, toggleMax, ui, until, valueOf, waitForForm }) {
  const [name] = pptxPictureAppearanceFixtures;
  await resize(1660, 1000);
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const node = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
  const image = (page, id) => node(page, id) + ' .slide-picture-frame > img';
  const action = label => hit(label, 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
  await until(() => evaluate(`Boolean(${ui('.file-row[aria-label="' + name + '"]')})`), 'PPTX colour sample is listed');
  await openOffice(name, paper(1));
  const documentId = await activeDocument();
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
  const picture = async (page, name) => (await deck()).slides[page - 1].elements.find(item => item.name === name);
  const working = await picture(1, 'Working plate');
  const reference = await picture(1, 'Local control');
  assert.equal(working.resourceId, reference.resourceId);
  const original = readFileSync(join(project, name));
  const pixels = (page, id, locations) => evaluate(`(() => {
    const bitmap = ${ui(image(page, id))};
    if (!bitmap?.complete || bitmap.naturalWidth !== 480) return [];
    const canvas = document.createElement('canvas');
    canvas.width = bitmap.naturalWidth; canvas.height = bitmap.naturalHeight;
    const context = canvas.getContext('2d');
    context.drawImage(bitmap, 0, 0);
    return ${JSON.stringify(locations)}.map(([x,y]) => Array.from(context.getImageData(x,y,1,1).data));
  })()`);
  const baseline = await until(async () => {
    const samples = await pixels(1, working.id, [[20, 20], [140, 20], [260, 20], [20, 180]]);
    return samples.length === 4 && samples;
  }, 'the source effect swatches are visible');
  assert.deepEqual(baseline[0], [255, 0, 255, 255]);
  assert.ok(baseline[1][3] > 120 && baseline[1][3] < 135);
  const submit = async (caption, values) => {
    await action(caption);
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
        const control = [...form.elements].find(item => item.getAttribute('aria-label') === label);
        if (!control) throw new Error('Missing image appearance control: ' + label);
        control.value = value;
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  await action('编辑');
  const selectable = node(1, working.id) + '[data-slide-shape]';
  await until(() => evaluate(`Boolean(${ui(selectable)})`), 'the picture is selectable in edit mode');
  await mouseClick(selectable);
  await tab('图片工具');
  await submit('设置透明色', { '目标颜色': '#ff00ff', '匹配不透明度 (%)': '100' });
  await until(async () => {
    const sample = await pixels(1, working.id, [[20, 20], [140, 20], [260, 20]]);
    const peer = await pixels(1, reference.id, [[20, 20]]);
    return sample[0]?.[3] === 0 && sample[1]?.join() === baseline[1].join()
      && sample[2]?.join() === baseline[2].join() && peer[0]?.join() === baseline[0].join();
  }, 'the opaque key is transparent while the same RGB at a different alpha and the shared peer stay visible');
  await submit('设置透明色', { '目标颜色': '#ff00ff', '匹配不透明度 (%)': String(baseline[1][3] * 100 / 255) });
  await until(async () => {
    const sample = await pixels(1, working.id, [[20, 20], [140, 20]]);
    return sample[0]?.[3] === 255 && sample[1]?.[3] === 0;
  }, 'an explicit translucent key matches only that alpha and replaces the previous key');
  await submit('设置透明色', { '目标颜色': '#ff00ff', '匹配不透明度 (%)': '100' });
  passed('PPTX-E192');
  await submit('图片亮度', { '亮度 (%)': '20' });
  const neutral = [[20, 180], [140, 180], [260, 180], [380, 180]];
  const measured = async () => (await pixels(1, working.id, neutral)).map(value => value[0]);
  await until(async () => (await measured()).join() === '83,147,211,255', 'brightness visibly shifts the original grayscale pixels');
  passed('PPTX-E193');
  await submit('图片对比度', { '对比度 (%)': '30' });
  await until(async () => (await measured()).join() === '53,144,235,255', 'combined contrast and brightness regenerate the visible pixels in the Office order');
  const rendered = await picture(1, 'Working plate');
  assert.deepEqual(rendered.pictureEffects.find(effect => effect.kind === 'lum'), { kind: 'lum', brightness: 20, contrast: 30 });
  passed('PPTX-E194');
  await saveDocument();
  const saved = readFileSync(join(project, name));
  const zip = unzipSync(saved);
  const xml = Buffer.from(zip['ppt/slides/slide1.xml']).toString();
  assert.match(xml, /<a:clrChange\b[^>]*useA="1"/u);
  assert.match(xml, /<a:lum\b(?=[^>]*\bbright="20000")(?=[^>]*\bcontrast="30000")/u);
  assert.deepEqual(zip['ppt/media/image.png'], unzipSync(original)['ppt/media/image.png']);
  if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-24-desktop-saved.pptx'), saved);
  await shot('checklist-pptx-picture-colour');
  const imported = await picture(2, 'Imported luminance plate');
  await reopenSavedOffice(name, paper(1));
  await until(async () => {
    const [keyed] = await pixels(1, working.id, [[20, 20]]);
    return keyed?.[3] === 0 && (await measured()).join() === '53,144,235,255';
  }, 'the cold reader paints the saved color key, brightness and contrast');
  await shot('checklist-pptx-picture-colour-cold');
  await valueOf('.slide-picker', '2');
  await until(async () => {
    const sample = await pixels(2, imported.id, [[20, 20], [140, 20]]);
    const crop = await evaluate(`parseFloat(${ui(image(2, imported.id))}?.style.left) > 8`);
    return crop && sample[0]?.[3] === 153 && Math.abs(sample[1]?.[3] - 77) <= 1
      && [85, 207, 194].every((channel, index) => Math.abs(sample[0][index] - channel) <= 1);
  }, 'an independently authored image shows signed source crop and both native opacity steps');
  passed('PPTX-P174', 'PPTX-P175');
  await shot('checklist-pptx-imported-picture-effects');
  await toggleMax(false);
  await resize(1280, 900);
}

export const pptxPictureExportFixtures = ['pptx-35-picture-native-glow-shadow-reflection.pptx'];
export async function checkPptxPictureExportDesktop({ activeDocument, evaluate, hit, host, mouseClick, openOffice, project, resize, shot, ui, until, passed }) {
  const { createHash } = await import('node:crypto');
  const { resolve } = await import('node:path');
  const { pathToFileURL } = await import('node:url');
  const { createPptxDocumentSession } = await installedModule('growth.document.pptx/dist/engine/pptxRuntime/session.js');
  const name=pptxPictureExportFixtures[0], path=join(project,name);
  const source=readFileSync(path);
  const d=createPptxDocumentSession(name,source);
  const target={shapeId:'4',slideId:'256'};
  d.apply({kind:'presentation.setImageCrop',...target,crop:{left:18,top:0,right:10,bottom:0}});
  d.apply({kind:'presentation.setPictureEffect',...target,effect:'outerShdw',
    settings:{radius:8,color:'#19263B',opacity:85,direction:0,distance:22}});
  const bytes=d.serialize();
  d.close();
  writeFileSync(path,bytes);
  const original=unzipSync(source)['ppt/media/image1.png'];
  const paper='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const image=paper+' [data-slide-shape="4"]';
  const action=label=>hit(label,'.document-ribbon:not([hidden]) button[aria-label="'+label+'"]:not(:disabled)');
  await resize(1640,1030);
  await openOffice(name,paper);
  await hit('edit the native picture','.document-mode[aria-label="编辑"]');
  await hit('select cropped picture',image);
  await until(()=>evaluate('Boolean('+ui(image+' [data-picture-shadow]')+')'),'paint the outer shadow before exporting');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const before=await status();
  await evaluate(`(()=>{
    const create=URL.createObjectURL,click=HTMLAnchorElement.prototype.click,blobs=new Map();
    window.capturedPictures=[];
    URL.createObjectURL=function(blob){const url=create.call(URL,blob);blobs.set(url,blob);return url};
    HTMLAnchorElement.prototype.click=function(){
      if (blobs.has(this.href)&&this.download) window.capturedPictures.push(blobs.get(this.href));
      else click.call(this);
    };
    window.restoreCapture=()=>{URL.createObjectURL=create;HTMLAnchorElement.prototype.click=click};
  })()`);
  try {
    await action('下载图片源文件');
    await until(()=>evaluate('window.capturedPictures.length===1'),'download original picture');
    await hit('object format tools','[role=tab][aria-label="对象格式"]');
    await action('导出选中对象图片');
    await until(()=>evaluate('window.capturedPictures.length===2'),'download picture with effects');
    const content=await evaluate(`(async()=>{
      const [raw,png]=window.capturedPictures;
      const source=await raw.arrayBuffer();
      const digest=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',source)),x=>x.toString(16).padStart(2,'0')).join('');
      const image=await createImageBitmap(png),c=document.createElement('canvas');
      c.width=image.width;c.height=image.height;
      const ctx=c.getContext('2d');
      ctx.drawImage(image,0,0);
      const pixels=ctx.getImageData(0,0,c.width,c.height).data;
      let transparent=0,shadow=0,opaque=0;
      for(let i=0;i<pixels.length;i+=4){
        if(pixels[i+3]===0) transparent++;
        else if(pixels[i+3]===255) opaque++;
        else if(pixels[i+2]>pixels[i] && pixels[i+2]<120)shadow++;
      }
      return {digest,width:c.width,height:c.height,transparent,shadow,opaque};
    })()`);
    assert.equal(content.digest,createHash('sha256').update(original).digest('hex'));
    assert.ok(content.width>150 && content.height>100 && content.opaque>500 && content.transparent>500 && content.shadow>200,JSON.stringify(content));
    const after=await status();
    assert.deepEqual([after.revision,after.cursor,after.dirty],[before.revision,before.cursor,before.dirty]);
    assert.deepEqual(readFileSync(path),bytes);
    await shot('checklist-pptx-35-export-includes-crop-and-shadow');
  } finally { await evaluate('window.restoreCapture()') }
  // Ignore selection overlays. Compare normalized object positions, source
  // pixels, cropping and effect ownership across all three live surfaces.
  const inspect=selector=>until(()=>evaluate(`(() => {
    const surface=${ui(selector)};
    if (!surface) return;
    const objects=[...surface.querySelectorAll('.slide-shape')];
    if (!objects.length || objects.some(obj=>[...obj.querySelectorAll('img')].some(img=>!img.complete || !img.naturalWidth))) return;
    return objects.map(obj=>({
      frame:[obj.style.left,obj.style.top,obj.style.width,obj.style.height],
      text:[...obj.querySelectorAll('.slide-text-paragraph')].map(p=>p.innerText).join(''),
      shadow:!!obj.querySelector('[data-picture-shadow]'),
      images:[...obj.querySelectorAll('img')].map(img=>{
        const canvas=document.createElement('canvas');canvas.width=32;canvas.height=18;
        canvas.getContext('2d').drawImage(img,0,0,32,18);
        return [img.style.left,img.style.width,img.naturalWidth,img.naturalHeight,canvas.toDataURL()];
      })
    }));
  })()`),'load picture comparison surface '+selector);
  const full=await inspect(paper);
  const thumbnail=await inspect('.office-nav [data-slide-number="1"] .slide-surface');
  assert.equal(full.length,7);
  assert.deepEqual(full.map(x=>x.shadow),[false,false,true,false,false,false,false]);
  assert.deepEqual(thumbnail,full);
  await hit('choose the show controls','.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]');
  await mouseClick('.document-ribbon:not([hidden]) button[aria-label="演讲者视图"]');
  await until(()=>evaluate('Boolean('+ui('.form-popover select[aria-label="放映屏幕"]')+')'),'choose a native display');
  await mouseClick('.form-popover button[type=submit]');
  const presenter=await inspect('.office-slideshow[open] .office-presenter-current .slide-surface');
  assert.deepEqual(presenter,full);
  await shot('pptx-35-presenter-current');
  await hit('close the presenter','.office-slideshow[open] button[aria-label="关闭"]');
  assert.equal((await status()).revision,before.revision);
  passed('K199 35 native shadow, crop, seven frames and normalized image pixels across editor, thumbnail and presenter');
}
