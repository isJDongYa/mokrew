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

const file = 'pptx-18-canvas-geometry-and-groups.pptx';
export const pptxShapeGalleryFixtures = [file];
const gallery = '.office-slide-shape-picker[role=menu]';
const ribbon = '.document-ribbon:not([hidden])';
const trigger = ribbon + ' button[aria-label="形状"]';
const canvas = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const tools = '.document-body[data-slide-draw-tool]';
const recent = '[data-slide-recent-shapes]';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const preset = id => `button[data-slide-shape-preset=${JSON.stringify(id)}]`;

export async function checkPptxShapeGalleryDesktop(context) {
  const { call, evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, ui, until } = context;
  const { box, cancel, deck, drawing, edit, history, mouse, nextFrame, open, painted, present, status, tab, tool, wait } = pptxGuideDesktopDriver(context);
  const path = join(project, file);
  const source = unzipSync(readFileSync(path));
  const recentUse = () => evaluate(`Array.from(${ui(gallery)}.querySelectorAll(${JSON.stringify(recent + ' button')}), tile => tile.dataset.slideShapePreset)`);
  const absent = selector => until(() => evaluate(`!${ui(selector)}`), 'close ' + selector);
  const clickAt = async selector => {
    const rect = await box(selector);
    const point = { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
    await mouse('mousePressed', point);
    await mouse('mouseReleased', point);
  };
  const key = async (key, windowsVirtualKeyCode) => {
    await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', key, code: key, windowsVirtualKeyCode });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, code: key, windowsVirtualKeyCode });
  };
  const showGallery = async () => {
    await tab('插入');
    await tool('形状');
    await wait(gallery, 'open the categorized native shape gallery');
    await nextFrame();
  };
  const select = async (id, prefix = '') => {
    const option = gallery + ' ' + prefix + preset(id);
    await evaluate(`${ui(option)}.scrollIntoView({block:'nearest'})`);
    await clickAt(option);
    await absent(gallery);
    await wait(tools, 'activate canvas drawing from the chosen preset');
  };
  const place = async (id, from, delta, applied) => {
    const before = await status();
    const rect = await box(canvas);
    const start = { x: rect.left + rect.width * from[0], y: rect.top + rect.height * from[1] };
    const end = { x: start.x + delta[0], y: start.y + delta[1] };
    await mouse('mousePressed', start);
    await mouse('mouseMoved', end);
    await wait(canvas + ' .office-slide-marquee', 'show the visual insertion preview');
    assert.equal((await status()).revision, before.revision);
    await mouse('mouseReleased', end);
    const item = await until(async () => (await deck()).slides[0].elements.find(shape => !applied.has(shape.id) && shape.geometry?.preset === id),
      'confirm the exact native preset chosen from the gallery');
    await painted();
    await wait(`${canvas} [data-slide-shape="${item.id}"].office-active-object`, 'select the newly created native object');
    assert.equal((await status()).cursor, before.cursor + 1);
    await history('撤销');
    await until(async () => !await drawing(item.id), 'undo only the gallery insertion');
    await history('重做');
    await until(async () => (await drawing(item.id))?.geometry.preset === id, 'redo the same native drawing ID');
    await painted();
    applied.add(item.id);
    return item;
  };

  await resize(1660, 990);
  await open(file);
  const before = await deck();
  const known = new Set(before.slides[0].elements.map(item => item.id));
  await showGallery();
  const catalog = await evaluate(`Array.from(${ui(gallery)}.querySelectorAll('[role=group]'), group => ({
    label: group.getAttribute('aria-label'), tiles: [...group.querySelectorAll('button')].map(tile => ({
      id: tile.dataset.slideShapePreset, paths: tile.querySelectorAll('svg path[d]').length, disabled: tile.disabled,
    })),
  }))`);
  assert.deepEqual(catalog.map(group => group.label), ['基本形状', '箭头', '星形', '自由路径', '连接线', '线条与括号',
    '矩形与边框', '符号与立体形状', '标注', '旗帜与卷轴', '流程图', '动作按钮']);
  const tiles = catalog.flatMap(group => group.tiles);
  assert.equal(tiles.length, 189, '187 DrawingML presets and two freeform tools');
  assert.equal(new Set(tiles.map(tile => tile.id)).size, 189);
  assert.ok(tiles.every(tile => tile.paths > 0 && !tile.disabled));
  const rect = await box(gallery + ' ' + preset('roundRect'));
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 });
  await until(() => evaluate(`Array.from(document.querySelectorAll('[role=tooltip]')).some(node => node.textContent === '圆角矩形')`),
    'read the workbench tooltip for the hovered vector icon');
  await shot('pptx-060-categorized-shapes-and-hover-name');
  await key('Home', 36);
  assert.equal(await evaluate('document.activeElement.dataset.slideShapePreset'), 'rect');
  await key('ArrowRight', 39);
  assert.equal(await evaluate('document.activeElement.dataset.slideShapePreset'), 'roundRect');
  const clean = await status();
  for (const id of ['parallelogram', 'hexagon', 'upArrow', 'actionButtonMovie']) {
    if (id !== 'parallelogram') await showGallery();
    await select(id);
    await cancel();
    await absent(tools);
    assert.equal((await status()).revision, clean.revision);
  }

  await showGallery();
  assert.deepEqual(await recentUse(), []);
  await select('rect');
  const first = await place('rect', [.12, .66], [102, 54], known);
  await showGallery();
  assert.deepEqual(await recentUse(), ['rect']);
  await select('ellipse');
  const ellipse = await place('ellipse', [.51, .71], [105, 67], known);
  await showGallery();
  assert.deepEqual(await recentUse(), ['ellipse', 'rect']);
  await select('rect', recent + ' ');
  const second = await place('rect', [.8, .73], [70, 50], known);
  await showGallery();
  assert.deepEqual(await recentUse(), ['rect', 'ellipse']);
  await select('bentConnector3');
  const connector = await place('bentConnector3', [.7, .2], [110, 70], known);
  assert.equal(connector.type, 'connector');

  await resize(1500, 146);
  await showGallery();
  assert.deepEqual(await recentUse(), ['bentConnector3', 'rect', 'ellipse']);
  const [panel, button] = await Promise.all([box(gallery), box(trigger)]);
  const viewport = await evaluate('({width:innerWidth,height:innerHeight})');
  assert.ok(panel.left >= 0 && panel.right <= viewport.width && panel.top >= 0 && panel.bottom <= viewport.height);
  assert.ok(panel.bottom < button.top, JSON.stringify({ panel, button, viewport }));
  await shot('pptx-060-gallery-flips-at-viewport-edge');
  await cancel();
  await absent(gallery);
  await resize(1660, 990);

  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
  const changed = Object.keys(source).filter(part => !Buffer.from(source[part]).equals(saved[part]));
  assert.deepEqual(changed, [before.slides[0].partPath]);
  await reopenSavedOffice(file, canvas);
  await edit();
  assert.equal((await deck()).slides[0].layout.partPath, before.slides[0].layout.partPath);
  await showGallery();
  assert.deepEqual(await recentUse(), ['bentConnector3', 'rect', 'ellipse']);
  await shot('pptx-060-gallery-recent-after-reopen');
  await cancel();
  await present();
  const objects = [first, ellipse, second, connector];
  const slide = await box(stage);
  for (const item of objects) {
    const shown = `${stage} [data-presentation-shape="${item.id}"] [data-geometry=${JSON.stringify(item.geometry.preset)}]`;
    await wait(shown, 'show the same native shape geometry in actual playback');
    const itemBox = await box(shown);
    assert.ok(Math.abs(itemBox.width / slide.width - item.bounds.width / before.slideSize.width) < .001);
    assert.deepEqual((await drawing(item.id)).bounds, item.bounds);
  }
  await shot('pptx-060-gallery-insertions-in-real-playback');
  await hit('close the actual presentation', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'pptx-060-shape-gallery-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-060-shape-gallery-proof.json'), JSON.stringify({
      catalog, flip: { panel, button, viewport }, recent: ['bentConnector3', 'rect', 'ellipse'], changed,
      objects: objects.map(item => ({ id: item.id, preset: item.geometry.preset, bounds: item.bounds })),
    }, null, 2) + '\n');
  }
  passed('PPTX-060 categorized geometry icons, tooltips, 187 enabled presets, usage history, edge placement and native drawings');
  await toggleMax(false);
}
