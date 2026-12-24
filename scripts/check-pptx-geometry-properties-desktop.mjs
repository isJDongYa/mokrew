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
export const pptxGeometryPropertiesFixtures = [fixture];
const panel = '.office-properties:not([hidden]) .office-slide-geometry-fields';
const labels = { x: '左（pt）', y: '上（pt）', width: '宽（pt）', height: '高（pt）', rotation: '角度（°）' };
const field = key => panel + ` input[aria-label=${JSON.stringify(labels[key])}]`;
const stepper = (key, direction) => panel + ' [data-slide-number-field=' + JSON.stringify(key) + '] [data-slide-number-step=' + JSON.stringify(direction) + ']';
const lock = panel + ' button[aria-label="锁定宽高比"]';
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const show = '.office-slideshow[open]';
const showPaper = show + ' .office-slideshow-viewport .slide-surface';
const emuPerPoint = 12_700;

export async function checkPptxGeometryPropertiesDesktop(context) {
  const { call, evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, ui, until } = context;
  const { deck, status, drawing, wait, box, edit, open, tab, tool, history, painted, nextFrame, mouse, hitShape, present } = pptxGuideDesktopDriver(context);
  const nativeAt = (id, test, description) => until(async () => {
    const shape = await drawing(id);
    return test(shape) && shape;
  }, description);
  const select = async (id, multiple = false) => {
    const point = await hitShape(id);
    const modifiers = multiple ? 8 : 0;
    await mouse('mousePressed', point, modifiers);
    await mouse('mouseReleased', point, modifiers);
    await wait(`${paper} [data-slide-shape="${id}"].office-active-object`, 'select native object ' + id);
    await nextFrame();
  };
  const properties = async () => {
    if (!await evaluate(`Boolean(${ui(panel)})`)) {
      await tab('视图');
      await tool('属性窗格');
    }
    await wait(panel, 'show the properties for the current selection');
  };
  const input = key => evaluate(`(() => {
    const input = ${ui(field(key))};
    return { value: input.value, mixed: input.placeholder, readOnly: input.readOnly };
  })()`);
  const key = async (key, code) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code });
  };
  const draft = async (id, text) => {
    await evaluate(`${ui(field(id))}.focus(); ${ui(field(id))}.select()`);
    if (text === '') await key('Backspace', 8);
    else await call('Input.insertText', { text: String(text) });
  };
  const write = async (id, text) => {
    await draft(id, text);
    await key('Enter', 13);
    await nextFrame();
  };

  await resize(1640, 980);
  const file = join(project, fixture);
  const original = unzipSync(readFileSync(file));
  await open(fixture);
  const presentation = await deck();
  const a = presentation.slides[0].elements.find(item => item.name === 'Intake gate');
  const b = presentation.slides[0].elements.find(item => item.name === 'Process check');
  await select(a.id);
  await properties();
  const edits = { x: 95.125, y: 161.5, width: 156.25, height: 60.125 };
  for (const [coordinate, points] of Object.entries(edits)) {
    await write(coordinate, points);
    await nativeAt(a.id, shape => shape.bounds[coordinate] === Math.round(points * emuPerPoint), 'publish exact ' + coordinate + ' in document units');
    await painted();
    assert.ok(Math.abs(Number((await input(coordinate)).value) - points) < .0001);
  }
  const beforeInvalid = await status();
  const invalid = [['x', ''], ['y', 3_000_000_000], ['width', -3], ['height', 0], ['rotation', 100_000]];
  const readError = () => evaluate(ui(panel + ' [role="status"]') + '.textContent');
  const errors = {};
  for (const [fieldId, text] of invalid) {
    const previous = await input(fieldId);
    await write(fieldId, text);
    assert.deepEqual(await input(fieldId), previous);
    errors[fieldId] = await readError();
    assert.ok(errors[fieldId].startsWith(labels[fieldId]), errors[fieldId]);
    assert.match(errors[fieldId], fieldId === 'x' ? /请输入数字/u : /至.*之间/u);
    assert.equal((await status()).cursor, beforeInvalid.cursor);
    assert.equal((await status()).revision, beforeInvalid.revision);
  }
  await shot('pptx-ui-018-invalid-number-reason');
  await draft('y', '162.5000');
  const unformatted = (await input('y')).value;
  assert.equal(unformatted, '162.5000');
  await key('Escape', 27);
  assert.equal((await input('y')).value, '161.5');
  assert.equal(await readError(), '');
  const validHeight = (await input('height')).value;
  await draft('height', '0');
  await evaluate(ui(field('height')) + '.blur()');
  assert.equal((await input('height')).value, validHeight);
  assert.equal(await readError(), errors.height);
  await draft('width', '0.5');
  await key('ArrowDown', 40);
  const lowerBound = (await input('width')).value;
  assert.equal(lowerBound, '0.00008');
  await key('Escape', 27);
  assert.equal((await input('width')).value, '156.25');
  await draft('rotation', '35791');
  await key('ArrowUp', 38);
  const upperBound = (await input('rotation')).value;
  assert.equal(upperBound, '35791.394117');
  await key('Escape', 27);
  assert.equal((await input('rotation')).value, '0');
  assert.equal((await status()).revision, beforeInvalid.revision);

  await evaluate(ui(field('x')) + '.focus()');
  await key('ArrowUp', 38);
  await key('ArrowUp', 38);
  await key('ArrowDown', 40);
  const leftAfterArrows = Math.round(edits.x * emuPerPoint) + emuPerPoint;
  const leftDisplay = Number((leftAfterArrows / emuPerPoint).toFixed(5));
  assert.equal(Number((await input('x')).value), leftDisplay);
  assert.equal((await status()).revision, beforeInvalid.revision);
  await draft('y', '164.1250');
  await key('Enter', 13);
  await nativeAt(a.id, shape => shape.bounds.x === leftAfterArrows && shape.bounds.y === Math.round(164.125 * emuPerPoint),
    'commit the arrow adjustments on blur and preserve them when committing the next field');
  assert.equal((await status()).cursor, beforeInvalid.cursor + 2);
  await painted();
  const beforeHold = await status();
  const holdSpinner = async () => {
    const point = await until(() => evaluate(`(() => {
      const node = ${ui(stepper('x', 'up'))};
      const bounds = node.getBoundingClientRect();
      const x = bounds.x + bounds.width / 2, y = bounds.y + bounds.height / 2;
      return node.contains(document.elementFromPoint(x, y)) && { x, y };
    })()`), 'hit the position number stepper');
    await mouse('mousePressed', point);
    const drafted = await until(async () => {
      const value = Number((await input('x')).value);
      return value >= leftDisplay + 3 && value;
    }, 'holding the stepper accumulates repeated draft changes');
    assert.equal((await status()).revision, beforeHold.revision);
    return { point, drafted };
  };
  const canceled = await holdSpinner();
  await key('Escape', 27);
  await mouse('mouseReleased', canceled.point);
  assert.equal(Number((await input('x')).value), leftDisplay);
  assert.equal((await status()).revision, beforeHold.revision);
  const held = await holdSpinner();
  await shot('pptx-ui-018-hold-position-stepper');
  await mouse('mouseReleased', held.point);
  const heldPosition = await nativeAt(a.id, shape => shape.bounds.x >= Math.round(held.drafted * emuPerPoint), 'commit the pointer hold on release');
  assert.equal((await status()).cursor, beforeHold.cursor + 1);
  await painted();
  await history('撤销');
  await nativeAt(a.id, shape => shape.bounds.x === leftAfterArrows, 'undo the entire held step as one native mutation');
  await painted();
  await history('重做');
  await nativeAt(a.id, shape => shape.bounds.x === heldPosition.bounds.x, 'redo the entire held step');
  await painted();
  const numeric = { unformatted, errors, lowerBound, upperBound, arrowBlur: leftDisplay, canceled: canceled.drafted,
    held: heldPosition.bounds.x / emuPerPoint, holdHistoryEntries: 1 };

  await select(b.id, true);
  assert.deepEqual(await input('rotation'), { value: '0', mixed: '', readOnly: true });
  assert.deepEqual(await input('x'), { value: '', mixed: '混合值', readOnly: true });
  assert.equal(await evaluate(`${ui(lock)}.getAttribute('aria-pressed')`), 'false');
  await select(a.id);
  assert.equal((await input('rotation')).readOnly, false);
  const beforeAngle = await drawing(a.id);
  await write('rotation', 18.375);
  const rotated = await nativeAt(a.id, shape => shape.rotation === 18.375, 'commit the fractional angle from the properties pane');
  assert.deepEqual(rotated.bounds, beforeAngle.bounds);
  await history('撤销');
  await nativeAt(a.id, shape => shape.rotation === 0, 'undo only the angle');
  await painted();
  assert.equal((await input('rotation')).value, '0');
  await history('重做');
  await nativeAt(a.id, shape => shape.rotation === 18.375, 'restore the angle on redo');
  await painted();
  assert.equal((await input('rotation')).value, '18.375');

  await hit('lock the aspect ratio from the size group', lock);
  await nativeAt(a.id, shape => shape.locks.noChangeAspect, 'store the native aspect lock');
  await wait(lock + '[aria-pressed="true"]', 'present the active lock');
  await write('width', 187.5);
  const resized = await nativeAt(a.id, shape => shape.bounds.width === 187.5 * emuPerPoint, 'write the requested width with the new lock');
  assert.equal(resized.bounds.height, Math.round(rotated.bounds.height * resized.bounds.width / rotated.bounds.width));
  await history('撤销');
  await nativeAt(a.id, shape => shape.bounds.width === rotated.bounds.width, 'undo the proportional size as one transaction');
  await history('重做');
  await nativeAt(a.id, shape => shape.bounds.width === resized.bounds.width, 'redo the proportional size as one transaction');
  await painted();
  assert.ok(Math.abs(Number((await input('height')).value) * emuPerPoint - resized.bounds.height) < .1);
  await shot('pptx-056-exact-properties-angle-and-lock');

  const selectedProperties = async () => {
    const entries = await Promise.all(Object.keys(labels).map(async key => [key, await input(key)]));
    return { fields: Object.fromEntries(entries), lock: await evaluate(`${ui(lock)}.getAttribute('aria-pressed')`),
      lockDisabled: await evaluate(`${ui(lock)}.disabled`) };
  };
  await select(b.id, true);
  const mixed = await selectedProperties();
  assert.ok(Object.values(mixed.fields).every(item => item.value === '' && item.mixed === '混合值' && item.readOnly));
  assert.equal(mixed.lock, 'mixed');
  assert.equal(mixed.lockDisabled, true);
  await shot('pptx-056-stable-mixed-selection-values');
  await select(b.id);
  await select(a.id, true);
  assert.deepEqual(await selectedProperties(), mixed);

  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  const changed = Object.keys(original).filter(part => !Buffer.from(original[part]).equals(saved[part]));
  assert.deepEqual(changed, [presentation.slides[0].partPath]);
  await reopenSavedOffice(fixture, paper);
  await edit();
  await select(a.id);
  await properties();
  const reopened = await drawing(a.id);
  assert.deepEqual(reopened.bounds, resized.bounds);
  assert.equal(reopened.rotation, resized.rotation);
  assert.equal((await input('rotation')).value, '18.375');
  assert.equal(await evaluate(`${ui(lock)}.getAttribute('aria-pressed')`), 'true');
  const layout = presentation.slides[0].layout.partPath;
  assert.equal((await deck()).slides[0].layout.partPath, layout);
  await present();
  const showDrawing = `${showPaper} [data-presentation-shape="${a.id}"]`;
  await wait(showDrawing, 'paint the selected drawing on the actual reopened stage');
  const [shown, slide] = await Promise.all([box(showDrawing), box(showPaper)]);
  const { x, y, width, height } = reopened.bounds;
  const expectedCenter = [(x + width / 2) / presentation.slideSize.width, (y + height / 2) / presentation.slideSize.height];
  const shownCenter = [(shown.left + shown.width / 2 - slide.left) / slide.width, (shown.top + shown.height / 2 - slide.top) / slide.height];
  assert.ok(shownCenter.every((value, axis) => Math.abs(value - expectedCenter[axis]) < .001));
  const matrix = await evaluate(`(() => {
    const matrix = new DOMMatrix(getComputedStyle(${ui(showDrawing)}).transform);
    return [matrix.a, matrix.b];
  })()`);
  const radians = reopened.rotation * Math.PI / 180;
  assert.ok(Math.abs(matrix[0] - Math.cos(radians)) < .001 && Math.abs(matrix[1] - Math.sin(radians)) < .001);
  await shot('pptx-056-reopened-precise-object-on-stage');
  await hit('close the real presentation', show + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-056-precise-geometry-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-056-precise-geometry-proof.json'), JSON.stringify({
      edited: a.id, compared: b.id, invalid, edits, numeric, mixed, bounds: reopened.bounds, rotation: reopened.rotation,
      locks: reopened.locks, layout, changed, shownCenter, matrix,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-018 native numeric drafts, range feedback, keyboard steps and one-transaction pointer hold');
  passed('PPTX-056 exact native properties, invalid input, mixed selection, lock, undo/redo and reopened playback');
  await toggleMax(false);
}
