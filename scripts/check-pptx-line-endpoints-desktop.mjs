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

const file = 'pptx-82-annex-h-preset-geometry-grid.pptx';
const flat = 'pptx-mokrew-20261211-horizontal-native-line.pptx';
export const pptxLineEndpointsFixtures = [file, flat];
const pageNumber = 7;
const surface = '.document-body .slide-surface:not([hidden])';
const scope = surface + `[data-document-page="${pageNumber}"]`;
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const shape = id => scope + ` [data-slide-shape="${id}"]`;
const line = id => shape(id) + ' > .office-slide-geometry > path';
const endpoint = (id, edge) => shape(id) + `.office-active-object [data-connector-end="${edge}"]`;
const preview = scope + ' .office-slide-connector-preview path';
const distance = (a,b) => Math.hypot(a.x - b.x, a.y - b.y);
const delta = (origin, end) => ({ x: end.x - origin.x, y: end.y - origin.y });

export async function checkPptxLineEndpointsDesktop(context) {
  const { call, evaluate, hit, openOffice, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until } = context;
  const { box, deck, drawing, edit: editFirst, history, mouse, nextFrame, open, painted: paintFirst, present, status,
    wait } = pptxGuideDesktopDriver(context);
  const targetFile = join(project, file);
  const source = unzipSync(readFileSync(targetFile));
  const currentPage = async () => (await deck()).slides[pageNumber - 1];
  const currentLine = async id => (await currentPage()).elements.find(item => item.id === id);
  const read = async (id, test, description) => until(async () => {
    const current = await currentLine(id);
    return test(current) && current;
  }, description);
  const painted = async () => {
    const { revision } = await status();
    await until(() => evaluate(`${ui(scope)}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`), 'paint the edited native line revision');
    await nextFrame();
  };
  const enter = async () => {
    const enter = '.document-mode[aria-label="编辑"]';
    if (await evaluate(`Boolean(${ui(enter)})`)) await hit('enter native drawing editing', enter);
    await wait('.document-mode[aria-label="只读"]:not([aria-busy])', 'show the editable presentation');
    await hit('activate the authored line slide', `.office-nav [data-slide-number="${pageNumber}"]`);
    await painted();
  };
  const points = (selector, fractions = [0, 1]) => evaluate(`(() => {
    const path = ${ui(selector)};
    if (!path) return;
    const length = path.getTotalLength(), transform = path.getScreenCTM();
    return ${JSON.stringify(fractions)}.map(fraction => {
      const point = path.getPointAtLength(fraction * length).matrixTransform(transform);
      return { x: point.x, y: point.y };
    });
  })()`);
  const strokeAt = async id => until(async () => {
    for (const point of await points(line(id), [.45,.6,.3,.75,.25])) {
      if (await evaluate(`document.elementFromPoint(${point.x}, ${point.y})?.closest('[data-slide-shape]')?.dataset.slideShape === ${JSON.stringify(id)}`)) return point;
    }
  }, 'hit the actual native line stroke');
  const select = async id => {
    const point = await strokeAt(id);
    await mouse('mousePressed', point);
    await mouse('mouseReleased', point);
    await wait(endpoint(id, 'end'), 'select the line with endpoint controls');
  };
  const checkHandle = async (id, edge) => {
    const match = endpoint(id, edge);
    const handle = await box(match);
    const point = { x: handle.left + handle.width / 2, y: handle.top + handle.height / 2 };
    assert.equal(await evaluate(`getComputedStyle(${ui(match)}).cursor`), 'crosshair');
    assert.equal(await evaluate(`document.elementFromPoint(${point.x},${point.y}) === ${ui(match)}`), true);
    return point;
  };
  const replay = async (id, before, after) => {
    await history('撤销');
    await read(id, item => JSON.stringify(item.bounds) === JSON.stringify(before.bounds), 'undo the line geometry');
    await history('重做');
    await read(id, item => JSON.stringify(item.bounds) === JSON.stringify(after.bounds), 'redo the line geometry');
    await painted();
  };
  const degrees = (a, b) => Math.atan2(b.y - a.y, b.x - a.x) * 180 / Math.PI;

  await resize(1660, 985);
  await openOffice(file, surface);
  await enter();
  const authored = await currentPage();
  await select('1120');
  assert.equal(await evaluate(`Array.from(${ui(shape('1120'))}.querySelectorAll('[data-connector-end]')).length`), 2);
  assert.equal(await evaluate(`Boolean(${ui(shape('1120') + ' :is(.office-slide-resize-handles,.office-slide-rotate-handle)')})`), false);
  const original = await currentLine('1120');
  const originalPoints = await points(line('1120'));
  const end = await checkHandle('1120', 'end');
  assert.ok(distance(end, originalPoints[1]) < 1);
  const target = { x: originalPoints[0].x + 188, y: originalPoints[0].y + 96 };
  const initialHistory = await status();
  await mouse('mousePressed', end);
  await mouse('mouseMoved', target);
  await wait(preview, 'preview the resized native line');
  const free = await points(preview);
  await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', key: 'Shift', code: 'ShiftLeft', windowsVirtualKeyCode: 16, modifiers: 8 });
  const stepped = await until(async () => {
    const pair = await points(preview);
    return pair && Math.abs(degrees(...pair) - 30) < .12 && pair;
  }, 'snap the endpoint to the 30 degree direction while the pointer is still');
  assert.ok(distance(stepped[0], originalPoints[0]) < 1);
  assert.notEqual(degrees(...free), degrees(...stepped));
  assert.equal((await status()).revision, initialHistory.revision);
  await shot('pptx-062-straight-line-endpoint-shift-step');
  await mouse('mouseReleased', target, 8);
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Shift', code: 'ShiftLeft', windowsVirtualKeyCode: 16, modifiers: 0 });
  const reshaped = await read('1120', item => item.bounds.width > original.bounds.width, 'commit the longer native line');
  await painted();
  assert.equal(reshaped.geometry.preset, 'line');
  assert.ok(Math.abs(Math.atan2(reshaped.bounds.height, reshaped.bounds.width) * 180 / Math.PI - 30) < .002);
  await replay('1120', original, reshaped);

  const initialMove = await points(line('1120'));
  const grab = await strokeAt('1120');
  await mouse('mousePressed', grab);
  await mouse('mouseMoved', { x: grab.x + 27, y: grab.y + 22 });
  await mouse('mouseReleased', { x: grab.x + 27, y: grab.y + 22 });
  const shifted = await read('1120', item => item.bounds.x !== reshaped.bounds.x && item.bounds.y !== reshaped.bounds.y, 'move the whole line from its stroke');
  await painted();
  const moved = await points(line('1120'));
  assert.ok(distance(delta(initialMove[0], moved[0]), delta(initialMove[1], moved[1])) < 1);
  assert.deepEqual([shifted.bounds.width, shifted.bounds.height], [reshaped.bounds.width, reshaped.bounds.height]);
  await replay('1120', reshaped, shifted);

  await select('1121');
  const inverseBefore = await currentLine('1121');
  const inverted = await points(line('1121'));
  const start = await checkHandle('1121', 'start');
  assert.ok(distance(start, inverted[0]) < 1 && inverted[0].y > inverted[1].y);
  await mouse('mousePressed', start);
  await mouse('mouseMoved', { x: start.x - 24, y: start.y + 20 });
  await mouse('mouseReleased', { x: start.x - 24, y: start.y + 20 });
  const inverseAfter = await read('1121', item => item.bounds.width !== inverseBefore.bounds.width, 'reshape the native inverse line without changing its preset');
  await painted();
  assert.equal(inverseAfter.geometry.preset, 'lineInv');
  assert.ok(distance((await points(line('1121')))[1], inverted[1]) < 1);
  await replay('1121', inverseBefore, inverseAfter);

  await saveDocument();
  const saved = unzipSync(readFileSync(targetFile));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
  const changed = Object.keys(source).filter(part => !Buffer.from(source[part]).equals(saved[part]));
  assert.deepEqual(changed, [authored.partPath]);
  await reopenSavedOffice(file, surface);
  await enter();
  assert.equal((await currentPage()).layout.partPath, authored.layout.partPath);
  await present();
  const shown = [];
  for (const savedLine of [shifted,inverseAfter]) {
    const selector = `${stage} [data-presentation-shape="${savedLine.id}"] > .office-slide-geometry > path`;
    await wait(selector, 'show the original native line in actual playback');
    const [a, b] = await points(selector);
    assert.ok(Math.abs(Math.abs(a.x - b.x) / (await box(stage)).width
      - savedLine.bounds.width / (await deck()).slideSize.width) < .001);
    shown.push({ id: savedLine.id, bounds: savedLine.bounds, direction: degrees(a,b) });
    assert.deepEqual((await currentLine(savedLine.id)).bounds, savedLine.bounds);
  }
  await shot('pptx-062-reopened-native-lines-on-stage');
  await hit('close the native slideshow', '.office-slideshow[open] button[aria-label="关闭"]');
  await toggleMax(false);

  await open(flat);
  const flatPath = join(project, flat);
  const flatSource = unzipSync(readFileSync(flatPath));
  const flatSlide = (await deck()).slides[0];
  const flatShape = `${surface}[data-document-page="1"] [data-slide-shape="4"]`;
  const horizontal = flatShape + ' > .office-slide-geometry > path';
  const initialFlat = await drawing('4');
  assert.equal(initialFlat.bounds.height, 0);
  const [flatStart, midpoint, flatEnd] = await points(horizontal, [0,.5,1]);
  assert.ok(Math.abs(flatStart.y - flatEnd.y) < .02);
  const centerHit = (point) => evaluate(`(() => {
    for (const offset of [0,.5,1,-.5,-1,2,-2]) {
      const x = ${Math.round(point.x)}, y = ${Math.round(point.y)} + offset;
      const target = document.elementFromPoint(x,y);
      if (target?.closest('[data-slide-shape]') === ${ui(flatShape)}) return {x,y};
    }
  })()`);
  const flatGrab = await centerHit(midpoint);
  assert.ok(flatGrab, JSON.stringify({ midpoint, flat: await box(flatShape), path: await box(horizontal) }));
  await mouse('mousePressed', flatGrab);
  const flatMove = { x: flatGrab.x + 42, y: flatGrab.y + 35 };
  await mouse('mouseMoved', flatMove);
  await mouse('mouseReleased', flatMove);
  const translated = await until(async () => {
    const item = await drawing('4');
    return item.bounds.y !== initialFlat.bounds.y && item;
  }, 'drag a zero-height native line by its body');
  await paintFirst();
  assert.equal(translated.bounds.height, 0);
  await history('撤销');
  await until(async () => (await drawing('4')).bounds.y === initialFlat.bounds.y, 'undo the unscaled horizontal line translation');
  await history('重做');
  await until(async () => (await drawing('4')).bounds.y === translated.bounds.y, 'restore the same native zero-height line');
  await paintFirst();

  const selectFlatEnd = async () => {
    const [currentMid] = await points(horizontal, [.5]);
    const clickBody = await centerHit(currentMid);
    assert.ok(clickBody);
    await mouse('mousePressed', clickBody);
    await mouse('mouseReleased', clickBody);
    const flatHandle = flatShape + ' [data-connector-end="end"]';
    await wait(flatHandle, 'keep the end of a zero-height line directly editable');
    const hitbox = await box(flatHandle);
    return { x: hitbox.left + hitbox.width / 2, y: hitbox.top + hitbox.height / 2 };
  };
  const right = await selectFlatEnd();
  const [anchor] = await points(horizontal);
  const reversedEnd = { x: anchor.x - 88, y: right.y };
  await mouse('mousePressed', right, 8);
  await mouse('mouseMoved', reversedEnd, 8);
  await wait(surface + ' .office-slide-connector-preview path', 'preview the end across the fixed start');
  await mouse('mouseReleased', reversedEnd, 8);
  const reversed = await until(async () => {
    const item = await drawing('4');
    return item.flipHorizontal && item;
  }, 'reverse the native horizontal connector');
  await paintFirst();
  assert.equal(reversed.bounds.height, 0);
  assert.equal(reversed.bounds.y, translated.bounds.y);
  assert.equal(reversed.bounds.x + reversed.bounds.width, translated.bounds.x);
  const [fixed, dragged] = await points(horizontal);
  assert.ok(distance(fixed, anchor) < .1 && distance(dragged, reversedEnd) < 1);
  await shot('pptx-062-horizontal-line-reversed');
  for (const [action,expected] of [['撤销',translated],['重做',reversed],['撤销',translated]]) {
    await history(action);
    await until(async () => !!(await drawing('4')).flipHorizontal === !!expected.flipHorizontal, 'restore connector direction');
    await paintFirst();
    assert.deepEqual((await drawing('4')).bounds, expected.bounds);
  }
  const endpointAt = await selectFlatEnd();
  const endAt = { x: endpointAt.x - 9, y: endpointAt.y + 48 };
  await mouse('mousePressed', endpointAt);
  await mouse('mouseMoved', endAt);
  await wait(surface + ' .office-slide-connector-preview path', 'preview a visible diagonal from the horizontal native line');
  await mouse('mouseReleased', endAt);
  const diagonal = await until(async () => {
    const item = await drawing('4');
    return item.bounds.height > 300_000 && item;
  }, 'project a drag from the zero-length axis into real document height');
  await paintFirst();
  assert.ok(distance((await points(horizontal))[1], endAt) < 1.25);
  await history('撤销');
  await until(async () => (await drawing('4')).bounds.height === 0, 'undo to the exact authored horizontal format');
  await history('重做');
  await until(async () => (await drawing('4')).bounds.height === diagonal.bounds.height, 'reapply the diagonal line from history');
  await history('撤销');
  await until(async () => (await drawing('4')).bounds.height === 0, 'keep the translated zero-height line in the saved file');
  await saveDocument();
  const flatSaved = unzipSync(readFileSync(flatPath));
  assert.deepEqual(Object.keys(flatSaved).sort(), Object.keys(flatSource).sort());
  assert.deepEqual(Object.keys(flatSource).filter(part => !Buffer.from(flatSource[part]).equals(flatSaved[part])), [flatSlide.partPath]);
  await reopenSavedOffice(flat, surface);
  await editFirst();
  assert.deepEqual((await drawing('4')).bounds, translated.bounds);
  assert.equal((await deck()).slides[0].layout.partPath, flatSlide.layout.partPath);
  await present();
  const horizontalShow = `${stage} [data-presentation-shape="4"] > .office-slide-geometry > path`;
  await wait(horizontalShow, 'show the saved exact horizontal line on the real stage');
  const [flatShowStart, flatShowEnd] = await points(horizontalShow);
  assert.ok(Math.abs(flatShowStart.y - flatShowEnd.y) < .02);
  await shot('pptx-062-zero-height-native-line-reopened-on-stage');
  await hit('close the playback of the horizontal line', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(targetFile, join(savedChecklistSamples, 'pptx-062-native-lines-reopened.pptx'));
    copyFileSync(flatPath, join(savedChecklistSamples, 'pptx-062-horizontal-line-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-062-line-endpoints-proof.json'), JSON.stringify({
      originalPoints, free, stepped, moved, shown, changed, horizontal: { before: initialFlat.bounds, translated: translated.bounds,
        reversed: reversed.bounds, diagonal: diagonal.bounds, playback: [flatShowStart, flatShowEnd] },
    }, null, 2) + '\n');
  }
  passed('PPTX-062 only endpoint handles, physical line-body movement, Shift angle step and native playback');
  await toggleMax(false);
}
