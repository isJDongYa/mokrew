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

const fixture = 'pptx-18-canvas-geometry-and-groups.pptx';
export const pptxDrawingConstraintsFixtures = [fixture];
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const outline = paper + ' > .office-slide-marquee';
const toolState = '.document-body[data-slide-draw-tool]';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-viewport .slide-surface';
const near = (actual, expected, tolerance = .75) => Math.abs(actual - expected) < tolerance;

export async function checkPptxDrawingConstraintsDesktop(context) {
  const { call, evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until } = context;
  const { box, deck, drawing, edit, history, mouse, open, painted, present, status, tab, tool, wait, cancel } = pptxGuideDesktopDriver(context);
  const file = join(project, fixture);
  const original = unzipSync(readFileSync(file));
  const arm = async (label, kind = 'preset') => {
    await tab('插入');
    if (kind === 'connector') await tool('连接线');
    else {
      await tool('形状');
      await hit('choose the preset to draw', `[role=menuitem][aria-label=${JSON.stringify(label)}]`);
    }
    await wait(toolState + `[data-slide-draw-tool="${kind}"]`, 'arm the corresponding native drawing tool');
  };
  const preview = condition => until(async () => {
    const live = await evaluate(`(() => {
      const node = ${ui(outline)};
      if (!node) return;
      const style = node.style;
      const transform = getComputedStyle(node).transform;
      const matrix = transform === 'none' ? undefined : new DOMMatrix(transform);
      return { x: parseFloat(style.left), y: parseFloat(style.top), width: parseFloat(style.width), height: parseFloat(style.height),
        angle: matrix ? Math.atan2(matrix.b, matrix.a) * 180 / Math.PI : null };
    })()`);
    return live && condition(live) && live;
  }, 'the preview follows the drawn geometry and the current modifier keys');
  const absent = () => until(() => evaluate(`!${ui(outline)} && !${ui(toolState)}`), 'clear the temporary drawing preview and tool state');
  const keys = (name, down, modifiers) => call('Input.dispatchKeyEvent', { type: down ? 'rawKeyDown' : 'keyUp',
    key: name, code: name + 'Left', windowsVirtualKeyCode: name === 'Shift' ? 16 : 18, modifiers });
  const start = async (position, modifiers = 0) => {
    const rect = await box(paper);
    const anchor = { x: rect.width * position[0], y: rect.height * position[1] };
    const at = (dx, dy) => ({ x: rect.left + anchor.x + dx, y: rect.top + anchor.y + dy });
    await mouse('mousePressed', at(0, 0), modifiers);
    return { anchor, rect, move: (dx, dy, mods = 0) => mouse('mouseMoved', at(dx, dy), mods),
      release: (dx, dy, mods = 0) => mouse('mouseReleased', at(dx, dy), mods) };
  };
  const commit = async (before, ids, predicate) => {
    const item = await until(async () => (await deck()).slides[0].elements.find(shape => !ids.has(shape.id) && predicate(shape)),
      'persist a single drawing matching the preview');
    await absent();
    await painted();
    await wait(`${paper} [data-slide-shape="${item.id}"].office-active-object`, 'select the object created on release');
    assert.equal((await status()).cursor, before.cursor + 1);
    await history('撤销');
    await until(async () => !await drawing(item.id), 'undo the new drawing in one native transaction');
    await history('重做');
    await until(async () => Boolean(await drawing(item.id)), 'redo the same native drawing ID');
    assert.deepEqual((await drawing(item.id)).bounds, item.bounds);
    await painted();
    return item;
  };

  await resize(1660, 990);
  await open(fixture);
  const initial = await deck();
  const shapeIds = new Set(initial.slides[0].elements.map(shape => shape.id));
  const nativePosition = ({ x, y, width, height }, rect) => ({ x: Math.round(x * initial.slideSize.width / rect.width),
    y: Math.round(y * initial.slideSize.height / rect.height), width: Math.round(width * initial.slideSize.width / rect.width),
    height: Math.round(height * initial.slideSize.height / rect.height) });
  const assertSameBox = (item, preview, rect) => {
    const native = nativePosition(preview, rect);
    for (const key of Object.keys(native)) {
      const scale = key === 'x' || key === 'width' ? rect.width / initial.slideSize.width : rect.height / initial.slideSize.height;
      assert.ok(Math.abs(item.bounds[key] - native[key]) * scale < .05,
        `${key} matches the preview within .05 DIP (${item.bounds[key]} versus ${native[key]})`);
    }
  };

  await tab('插入');
  const hint = await evaluate(`${ui('.document-ribbon button[aria-label="形状"]')}.dataset.hint`);
  assert.match(hint, /Shift.*Option|Shift.*Alt/u);
  await arm('矩形');
  const beforeSquare = await status();
  const squareDrag = await start([.17, .72]);
  await squareDrag.move(94, 41);
  const free = await preview(box => near(box.width, 94) && near(box.height, 41));
  await keys('Shift', true, 8);
  const square = await preview(box => near(box.width, 94) && near(box.height, 94));
  await keys('Shift', false, 0);
  await preview(box => near(box.width, free.width) && near(box.height, free.height));
  await keys('Shift', true, 8);
  await preview(box => near(box.width, square.width) && near(box.height, square.height));
  assert.equal((await status()).revision, beforeSquare.revision);
  await squareDrag.release(94, 41, 8);
  await keys('Shift', false, 0);
  const rectangle = await commit(beforeSquare, shapeIds, shape => shape.geometry?.preset === 'rect');
  assert.equal(rectangle.bounds.width, rectangle.bounds.height);
  assertSameBox(rectangle, square, squareDrag.rect);
  shapeIds.add(rectangle.id);

  await arm('椭圆');
  const beforeCircle = await status();
  const circleDrag = await start([.62, .64]);
  const centered = box => near(box.x + box.width / 2, circleDrag.anchor.x) && near(box.y + box.height / 2, circleDrag.anchor.y);
  await circleDrag.move(58, 31);
  await preview(box => near(box.width, 58) && near(box.height, 31));
  await keys('Alt', true, 1);
  const oval = await preview(box => centered(box) && near(box.width, 116) && near(box.height, 62));
  await keys('Shift', true, 9);
  await preview(box => centered(box) && near(box.width, 116) && near(box.height, 116));
  const quadrants = [];
  for (const [x, y] of [[-65, 42], [-68, -42], [77, -37], [72, 42]]) {
    await circleDrag.move(x, y, 9);
    quadrants.push(await preview(box => centered(box) && near(box.width, 2 * Math.abs(x)) && near(box.height, box.width)));
  }
  await keys('Alt', false, 8);
  await preview(box => near(box.x, circleDrag.anchor.x) && near(box.y, circleDrag.anchor.y) && near(box.width, 72) && near(box.height, 72));
  await keys('Alt', true, 9);
  const circle = await preview(box => centered(box) && near(box.width, 144) && near(box.height, 144));
  assert.equal((await status()).revision, beforeCircle.revision);
  await shot('pptx-059-centered-circle-drawing-preview');
  await circleDrag.release(72, 42, 9);
  await keys('Shift', false, 1);
  await keys('Alt', false, 0);
  const ellipse = await commit(beforeCircle, shapeIds, shape => shape.geometry?.preset === 'ellipse');
  assert.equal(ellipse.bounds.width, ellipse.bounds.height);
  assertSameBox(ellipse, circle, circleDrag.rect);
  shapeIds.add(ellipse.id);

  await arm('连接线', 'connector');
  const beforeLine = await status();
  const lineDrag = await start([.41, .24]);
  await lineDrag.move(-103, -41);
  const diagonal = await preview(box => Math.abs(box.angle + 158.3) < 1);
  await keys('Shift', true, 8);
  const stepped = await preview(box => near(box.angle, -165, .1));
  await keys('Shift', false, 0);
  await preview(box => near(box.angle, diagonal.angle, .1));
  await keys('Shift', true, 8);
  await preview(box => near(box.angle, stepped.angle, .1));
  assert.equal((await status()).revision, beforeLine.revision);
  await shot('pptx-059-snapped-connector-drawing-preview');
  await lineDrag.release(-103, -41, 8);
  await keys('Shift', false, 0);
  const connector = await commit(beforeLine, shapeIds, shape => shape.type === 'connector');
  const lineAngle = Math.atan2(-connector.bounds.height, -connector.bounds.width) * 180 / Math.PI;
  assert.ok(near(lineAngle, -165, .001));
  assert.ok(connector.flipHorizontal && connector.flipVertical);

  const axes = [];
  shapeIds.add(connector.id);
  for (const [dx,dy,mods] of [[-135,0,0],[0,121,8]]) {
    await arm('连接线', 'connector');
    const before = await status();
    const drag = await start([.78,.28]);
    await drag.move(dx,dy,mods);
    await preview(box => near(Math.abs(box.angle), dx ? 180 : 90, .01));
    await drag.release(dx,dy,mods);
    const axis = await commit(before,shapeIds,item => item.type === 'connector');
    assert.equal(axis.bounds[dx ? 'height' : 'width'], 0);
    assert.ok(axis.bounds[dx ? 'width' : 'height'] > 0);
    assert.equal(Boolean(axis.flipHorizontal), dx < 0);
    assert.equal(Boolean(axis.flipVertical), dy < 0);
    shapeIds.add(axis.id);
    axes.push(axis);
  }

  const beforeCancel = await status();
  await arm('矩形');
  const canceled = await start([.95, .72]);
  await canceled.move(104, -100, 9);
  const nearEdge = await preview(box => near(box.x + box.width / 2, canceled.anchor.x)
    && near(box.y + box.height / 2, canceled.anchor.y) && near(box.width, box.height)
    && near(box.x + box.width, canceled.rect.width));
  await cancel();
  await canceled.release(104, -100, 9);
  await absent();
  assert.equal((await status()).revision, beforeCancel.revision);
  assert.equal((await deck()).slides[0].elements.length, initial.slides[0].elements.length + 3 + axes.length);

  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  const changed = Object.keys(original).filter(part => !Buffer.from(original[part]).equals(saved[part]));
  assert.deepEqual(changed, [initial.slides[0].partPath]);
  await reopenSavedOffice(fixture, paper);
  await edit();
  assert.equal((await deck()).slides[0].layout.partPath, initial.slides[0].layout.partPath);
  const authored = [rectangle, ellipse, connector, ...axes];
  for (const item of authored) {
    const reopened = await drawing(item.id);
    assert.deepEqual(reopened.bounds, item.bounds);
    assert.equal(reopened.flipHorizontal, item.flipHorizontal);
    assert.equal(reopened.flipVertical, item.flipVertical);
  }
  await present();
  const slide = await box(stage);
  for (const item of authored) {
    const target = `${stage} [data-presentation-shape="${item.id}"]`;
    await wait(target, 'play a saved drawing on the actual stage');
    if (axes.includes(item)) {
      const path = target + ' > .office-slide-geometry > path';
      await wait(path, 'show the new line on its original axis');
      const [a,b] = await evaluate(`(() => {
        const p = ${ui(path)}, m = p.getScreenCTM();
        return [0,p.getTotalLength()].map(t => { const {x,y} = p.getPointAtLength(t).matrixTransform(m); return {x,y} });
      })()`);
      const { x, y, width, height } = item.bounds;
      const screen = (x,y) => ({ x: slide.left + x * slide.width / initial.slideSize.width,
        y: slide.top + y * slide.height / initial.slideSize.height });
      const from = screen(x + width, y), to = screen(x, y + height);
      for (const [actual,expected] of [[a,from],[b,to]]) assert.ok(Math.hypot(actual.x - expected.x, actual.y - expected.y) < 1);
      assert.ok(Math.abs(width ? a.y - b.y : a.x - b.x) < .02);
      continue;
    }
    const displayed = await box(target);
    assert.ok(near((displayed.left - slide.left) / slide.width, item.bounds.x / initial.slideSize.width, .001));
    assert.ok(near(displayed.width / slide.width, item.bounds.width / initial.slideSize.width, .001));
    assert.ok(near(displayed.height / slide.height, item.bounds.height / initial.slideSize.height, .001));
  }
  await shot('pptx-059-constrained-drawings-reopened-on-stage');
  await hit('close the actual presentation', show + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-059-constrained-drawings-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-059-drawing-constraints-proof.json'), JSON.stringify({
      hint, free, square, oval, quadrants, circle, diagonal, stepped, lineAngle, nearEdge,
      authored: authored.map(({ id, bounds, flipHorizontal, flipVertical }) => ({ id, bounds, flipHorizontal, flipVertical })), changed,
    }, null, 2) + '\n');
  }
  passed('PPTX-059 drawing constraints, four quadrants, stationary modifiers, cancellation and reopened playback');
  await toggleMax(false);
}
