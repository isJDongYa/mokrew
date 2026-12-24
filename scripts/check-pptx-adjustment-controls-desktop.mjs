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

const file = 'pptx-43-native-contours-and-fills.pptx';
export const pptxAdjustmentControlsFixtures = [file];
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const readout = '.office-slide-gesture-readout';
const shape = id => `${paper} [data-slide-shape="${id}"]`;
const vector = id => shape(id) + ' > .office-slide-geometry';
const handle = (id, index = 0) => shape(id) + `.office-active-object [data-adjustment-handle="${index}"]`;
const gap = (a, b) => Math.hypot(a.x - b.x, a.y - b.y);
const guide = (item, name) => Number(item.geometry.adjustments.find(value => value.name === name)?.formula.replace(/^val /u, ''));

export async function checkPptxAdjustmentControlsDesktop(context) {
  const { evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until, valueOf } = context;
  const { box, cancel, deck, edit, history, hitShape, mouse, nextFrame, open, painted, present, status, tab, tool, wait } = pptxGuideDesktopDriver(context);
  const targetFile = join(project, file);
  const source = unzipSync(readFileSync(targetFile));
  const current = async id => {
    function find(items) {
      for (const item of items) {
        if (item.id === id) return item;
        const child = item.children && find(item.children);
        if (child) return child;
      }
    }
    return find((await deck()).slides[0].elements);
  };
  const paths = id => evaluate(`Array.from(${ui(vector(id))}.querySelectorAll(':scope > path'), path => path.getAttribute('d'))`);
  const screenPoint = (id, x, y) => evaluate(`(() => {
    const at = new DOMPoint(${x}, ${y}).matrixTransform(${ui(vector(id))}.getScreenCTM());
    return { x: at.x, y: at.y };
  })()`);
  const actual = async selector => {
    const box = await evaluate(`${ui(selector)}.getBoundingClientRect().toJSON()`);
    return { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  };
  const select = async (id, additive = false) => {
    const pointer = await hitShape(id);
    const click = async () => {
      await mouse('mousePressed', pointer, additive ? 8 : 0);
      await mouse('mouseReleased', pointer, additive ? 8 : 0);
      await nextFrame();
    };
    await click();
    if (!additive && !await evaluate(`Boolean(${ui(shape(id) + '.office-active-object')})`)) await click();
    await wait(shape(id) + '.office-active-object', 'select drawing geometry ' + id);
  };
  const nativePath = async (id, test, explanation) => until(async () => {
    const item = await current(id);
    return test(item) && item;
  }, explanation);
  const restoreShape = async (id, old, edited) => {
    const names = value => JSON.stringify(value.geometry.adjustments);
    await history('撤销');
    await nativePath(id, item => names(item) === names(old), 'undo the adjustment guides');
    await history('重做');
    await nativePath(id, item => names(item) === names(edited), 'redo the adjustment guides');
    await painted();
  };
  const drag = async (id, index, target, check, discard = false) => {
    await wait(handle(id,index), 'expose the native shape adjustment handle');
    const start = await actual(handle(id,index));
    const clicked = await evaluate(`document.elementFromPoint(${start.x},${start.y}) === ${ui(handle(id,index))}`);
    assert.equal(clicked, true);
    await mouse('mousePressed', start);
    await mouse('mouseMoved', target);
    if (check) await check();
    if (discard) await cancel();
    await mouse('mouseReleased', target);
    await until(() => evaluate(`!${ui(readout)} && !${ui(paper + ' [data-slide-adjustment-limit]')}`),
      'remove the temporary adjustment readout and limit outline');
  };
  const location = async (id, index = 0) => {
    const model = (await current(id)).geometry.handles[index];
    const expected = await screenPoint(id, model.x, model.y);
    const display = await actual(handle(id,index));
    assert.ok(gap(expected, display) < 1, JSON.stringify({ expected, display }));
    return display;
  };
  async function place(label, preset, from, delta) {
    const old = new Set((await deck()).slides[0].elements.map(item => item.id));
    await tab('插入');
    await tool('形状');
    await hit('choose ' + label, `.office-slide-shape-picker [role=menuitem][aria-label=${JSON.stringify(label)}]`);
    await wait('.document-body[data-slide-draw-tool="preset"]', 'arm the selected native preset');
    const rect = await box(paper);
    const at = { x: rect.left + rect.width * from[0], y: rect.top + rect.height * from[1] };
    await mouse('mousePressed', at);
    const finish = { x: at.x + delta[0], y: at.y + delta[1] };
    await mouse('mouseMoved', finish);
    await mouse('mouseReleased', finish);
    const added = await until(async () => (await deck()).slides[0].elements.find(item => !old.has(item.id) && item.geometry?.preset === preset),
      'create the actual preset shape for grouped adjustment');
    await painted();
    return added;
  }

  await resize(1660, 985);
  await open(file);
  const initial = (await deck()).slides[0];
  const round = await current('5');
  const roundPath = await paths('5');
  await select('5');
  await wait(handle('5'), 'expose the actual rounded rectangle control');
  const colors = {};
  for (const [theme, mode] of [['深色', 'dark'], ['浅色', 'light']]) {
    await switchDesktopTheme(context, theme, mode);
    await wait(handle('5'), 'preserve the selected adjustment when applying the workbench theme');
    colors[mode] = await until(() => evaluate(`(() => {
      const css = getComputedStyle(${ui(handle('5'))});
      const token = css.getPropertyValue('--slide-adjust-fill').trim();
      const rgb = token.match(/[0-9a-f]{2}/gi)?.map(value => parseInt(value,16));
      if (!rgb || css.backgroundColor !== 'rgb(' + rgb.join(', ') + ')') return;
      const matrix = new DOMMatrix(css.transform);
      return { token, fill: css.backgroundColor, rotation: Math.atan2(matrix.b, matrix.a) * 180 / Math.PI };
    })()`), 'wait for the themed adjustment handle color to settle');
    const rgb = colors[mode].token.match(/[0-9a-f]{2}/giu).map(value => parseInt(value, 16));
    assert.equal(colors[mode].fill, `rgb(${rgb.join(', ')})`);
    assert.ok(Math.abs(colors[mode].rotation - 45) < .01);
  }
  assert.notEqual(colors.dark.fill, colors.light.fill);
  assert.equal(await evaluate(`Boolean(${ui(shape('5') + ' [data-adjustment-handle="1"]')})`), false);
  const baseRevision = (await status()).revision;
  await drag('5', 0, await screenPoint('5', round.bounds.width * .65, 0), async () => {
    await wait(handle('5') + '[data-slide-adjustment-limit]', 'show a visible maximum on the actual adjustment control');
    assert.match(await evaluate(`${ui(readout)}.textContent`), /已达最大值/u);
    assert.notDeepEqual(await paths('5'), roundPath);
    assert.equal((await status()).revision, baseRevision);
    await shot('pptx-061-rounded-corner-maximum');
  }, true);
  assert.deepEqual(await paths('5'), roundPath);
  assert.equal((await status()).revision, baseRevision);
  await drag('5', 0, await screenPoint('5', -round.bounds.width * .13, 0), async () => {
    await wait(handle('5') + '[data-slide-adjustment-limit]', 'show a visible minimum on the actual adjustment control');
    assert.match(await evaluate(`${ui(readout)}.textContent`), /已达最小值/u);
  });
  const roundEdit = await nativePath('5', item => guide(item, 'adj') === 0, 'commit the native rounded corner radius at its lower limit');
  await restoreShape('5', round, roundEdit);

  const arrow = await place('右箭头', 'rightArrow', [.11,.65], [137,94]);
  const star = await place('星形', 'star5', [.3,.67], [111,100]);
  await select(arrow.id);
  await select(star.id, true);
  await tab('对象格式');
  await tool('组合');
  const group = await until(async () => (await deck()).slides[0].elements.find(item => item.type === 'group'
    && item.children?.some(child => child.id === arrow.id) && item.children.some(child => child.id === star.id)),
  'create a native group containing the arrow and star');
  await painted();
  await tab('视图');
  await tool('属性窗格');
  const rotation = '.office-properties:not([hidden]) input[aria-label="角度（°）"]';
  await wait(rotation, 'open the native group angle field');
  await valueOf(rotation, '28');
  await nativePath(group.id, item => item.rotation === 28, 'rotate the actual native parent group');
  await painted();
  await hit('return to the full native slide canvas', '.office-properties:not([hidden]) button[aria-label="关闭窗格"]');

  await select(arrow.id);
  await wait(handle(arrow.id, 1), 'expose both native block arrow guides');
  assert.equal(await evaluate(`Boolean(${ui(handle(arrow.id,2))})`), false);
  const beforeArrow = await current(arrow.id);
  const beforeArrowPath = await paths(arrow.id);
  const arrowLocal = beforeArrow.geometry.handles[0];
  const arrowStart = await location(arrow.id);
  const arrowToward = await screenPoint(arrow.id, arrowLocal.x, beforeArrow.bounds.height * .38);
  await drag(arrow.id, 0, arrowToward, async () => {
    await until(async () => JSON.stringify(await paths(arrow.id)) !== JSON.stringify(beforeArrowPath), 'redraw the native arrow shaft inside the rotated group');
    const at = await actual(handle(arrow.id));
    assert.ok(gap(at, arrowToward) < 1.5 && gap(at, arrowStart) > 5);
    await shot('pptx-061-rotate-group-arrow-shaft-preview');
  });
  const arrowAfter = await nativePath(arrow.id, item => Number.isFinite(guide(item, 'adj1')),
    'store the arrow shaft guide in local coordinates');
  assert.ok(Math.abs(guide(arrowAfter, 'adj1') - 24_000) < 1_500);
  await restoreShape(arrow.id, beforeArrow, arrowAfter);

  await select(star.id);
  await wait(handle(star.id), 'expose the star ratio guide in the same rotated group');
  const beforeStar = await current(star.id);
  const starPath = await paths(star.id);
  const starLocal = beforeStar.geometry.handles[0];
  const starToward = await screenPoint(star.id, starLocal.x, starLocal.y + beforeStar.bounds.height * .075);
  await drag(star.id, 0, starToward, () => until(async () => JSON.stringify(await paths(star.id)) !== JSON.stringify(starPath),
    'redraw the inner radius of the star before writing'));
  const starAfter = await nativePath(star.id, item => Number.isFinite(guide(item, 'adj')), 'commit the separate native star guide');
  assert.notDeepEqual(starAfter.geometry.paths, beforeStar.geometry.paths);
  await restoreShape(star.id, beforeStar, starAfter);

  const elbow = await current('8');
  assert.deepEqual([elbow.type, elbow.geometry.preset], ['connector', 'bentConnector3']);
  const selectElbow = await until(() => evaluate(`(() => {
    const path = ${ui(vector('8') + ' > path')};
    const length = path.getTotalLength();
    for (const fraction of [.5,.25,.7,.4,.6]) {
      const point = path.getPointAtLength(length * fraction).matrixTransform(path.getScreenCTM());
      if (document.elementFromPoint(point.x,point.y)?.closest('[data-slide-shape]')?.dataset.slideShape === '8') return { x: point.x, y: point.y };
    }
  })()`), 'select the authored elbow on its actual stroke');
  await mouse('mousePressed', selectElbow);
  await mouse('mouseReleased', selectElbow);
  await wait(handle('8'), 'expose the eligible native elbow handle');
  const previousElbowPath = (await paths('8'))[0];
  const oldElbow = await location('8');
  const outgoing = await screenPoint('8', elbow.bounds.width * .005, elbow.geometry.handles[0].y);
  let limitedPath;
  await drag('8', 0, outgoing, async () => {
    await wait(handle('8') + '[data-slide-adjustment-limit]', 'limit the cable bend before a line segment vanishes');
    assert.match(await evaluate(`${ui(readout)}.textContent`), /已达最短线段 .* pt · 90°/u);
    limitedPath = (await paths('8'))[0];
    assert.notEqual(limitedPath, previousElbowPath);
    await shot('pptx-065-visible-minimum-segment-and-right-angle');
  });
  const elbowAfter = await nativePath('8', item => item.geometry.paths[0].d === limitedPath, 'save the elbow guide after the constrained preview');
  const route = limitedPath.match(/-?\d+(?:\.\d+)?/gu).map(Number);
  assert.deepEqual(route.slice(0,2), [0,0]);
  assert.deepEqual(route.slice(-2), [elbow.bounds.width, elbow.bounds.height]);
  assert.equal(route[2], route[4]);
  assert.equal(route[3], 0);
  assert.equal(route[5], elbow.bounds.height);
  assert.ok(route[2] >= Math.min(8 * 12_700, elbow.bounds.width / 3) - 2);
  assert.deepEqual([elbowAfter.startConnection, elbowAfter.endConnection], [elbow.startConnection, elbow.endConnection]);
  assert.deepEqual(elbowAfter.bounds, elbow.bounds);
  await restoreShape('8', elbow, elbowAfter);
  assert.ok(gap(await location('8'), oldElbow) > 4);

  await saveDocument();
  const saved = unzipSync(readFileSync(targetFile));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
  const changed = Object.keys(source).filter(part => !Buffer.from(source[part]).equals(saved[part]));
  assert.deepEqual(changed, [initial.partPath]);
  await reopenSavedOffice(file,paper);
  await edit();
  assert.equal((await deck()).slides[0].layout.partPath, initial.layout.partPath);
  assert.equal((await current(group.id)).rotation, 28);
  const edits = [roundEdit, arrowAfter, starAfter, elbowAfter];
  for (const item of edits) {
    assert.deepEqual((await current(item.id)).geometry.adjustments, item.geometry.adjustments);
    assert.deepEqual(await paths(item.id), item.geometry.paths.map(path => path.d));
  }
  await present();
  for (const item of edits) {
    const selector = `${stage} [data-presentation-shape="${item.id}"] > .office-slide-geometry > path`;
    await wait(selector, 'paint the adjusted native contour in actual playback');
    assert.equal(await evaluate(`${ui(selector)}.getAttribute('d')`), item.geometry.paths[0].d);
  }
  await shot('pptx-061-065-reopened-shapes-and-elbow-on-stage');
  await hit('close the actual playback', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(targetFile, join(savedChecklistSamples, 'pptx-061-065-adjustment-controls-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-061-065-adjustment-controls-proof.json'), JSON.stringify({
      colors, group: { id: group.id, rotation: 28 }, route, oldElbow, layout: initial.layout.partPath, changed,
      edits: edits.map(item => ({ id: item.id, guides: item.geometry.adjustments,
        ...(item.type === 'connector' ? { start: item.startConnection, end: item.endConnection } : {}) })),
    }, null, 2) + '\n');
  }
  passed('PPTX-061', 'PPTX-065');
  await toggleMax(false);
}
