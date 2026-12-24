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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'pptx-10-saved-view-and-guides.pptx';
const neighbor = 'pptx-18-canvas-geometry-and-groups.pptx';
const frame = '.document-pane .office-center > .document-body';
const first = '.slide-surface[data-document-page="1"]:not([hidden])';
const page = frame + ' ' + first;
const mark = page + ' [data-slide-text-object="slide:5"]';
const zoom = '.document-pane .slide-zoom-controls input[data-zoom]';
const reader = '.document-reading-controls:not([hidden])';
const name = value => '.tab button.title[aria-label=' + JSON.stringify(value) + ']';
export const pptxSlideViewportFixtures = [fixture, neighbor];

export async function checkPptxSlideViewportDesktop(context) {
  const { activeDocument, call, evaluate, host, hit, mousePoint, openOffice, passed, project,
    readable, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf } = context;
  const file = join(project, fixture);
  const original = readFileSync(file);
  const otherFile = join(project, neighbor);
  const originalOther = readFileSync(otherFile);
  const dispatch = (action, id, fields = {}) => host.runtime.dispatch(action, { id, ...fields });
  const state = id => dispatch('document.status', id);
  const projection = async id => (await dispatch('document.preview', id)).content.presentation;
  const history = ({ revision, cursor, cleanCursor, dirty, canUndo, canRedo }) =>
    ({ revision, cursor, cleanCursor, dirty, canUndo, canRedo });
  const editHistory = ({ cursor, cleanCursor, dirty, canUndo, canRedo }) =>
    ({ cursor, cleanCursor, dirty, canUndo, canRedo });
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');

  async function measure(selector = mark) {
    return evaluate(`(() => {
      const view = ${ui(frame)}, page = ${ui(page)}, shape = ${ui(selector)};
      const bounds = page?.getBoundingClientRect();
      const object = shape?.getBoundingClientRect();
      if (!view?.clientWidth || !view.clientHeight || !bounds?.width || !object?.width) return;
      const region = view.getBoundingClientRect();
      const centerX = region.left + view.clientLeft + view.clientWidth / 2;
      const centerY = region.top + view.clientTop + view.clientHeight / 2;
      return { id: page.dataset.slideId,
        x: (centerX - bounds.left) / bounds.width, y: (centerY - bounds.top) / bounds.height,
        scrollX: view.scrollLeft, scrollY: view.scrollTop,
        maxX: view.scrollWidth - view.clientWidth, maxY: view.scrollHeight - view.clientHeight,
        width: bounds.width, height: bounds.height,
        object: { x: object.left - bounds.left, y: object.top - bounds.top, width: object.width, height: object.height },
        zoom: ${ui(zoom)}?.value };
    })()`);
  }
  async function setZoom(percent) {
    await until(() => evaluate(ui(zoom) + '?.getClientRects().length'), 'show the active canvas zoom');
    const input = ui(zoom);
    await evaluate(input + '.focus();' + input + '.select()');
    await call('Input.insertText', { text: percent + '%' });
    const inputKey = { key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...inputKey });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...inputKey });
    await until(async () => await evaluate(input + '.value') === percent + '%', 'apply ' + percent + '% native slide zoom');
  }
  async function pan(x, y, selector = mark) {
    const before = await until(async () => {
      const first = await measure(selector);
      if (!first) return;
      await settle();
      const next = await measure(selector);
      return next && ['maxX','maxY','scrollX','scrollY','width','height'].every(key => first[key] === next[key]) && next;
    }, 'settle the canvas after mounting the reader or editor before wheel input');
    assert.ok(before.maxX > 120 && before.maxY > 120, JSON.stringify(before));
    const expected = { x: Math.round(x * before.maxX), y: Math.round(y * before.maxY) };
    await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...await mousePoint(frame),
      deltaX: expected.x - before.scrollX, deltaY: expected.y - before.scrollY });
    await until(async () => {
      const actual = await measure(selector);
      return actual && Math.abs(actual.scrollX - expected.x) <= 3 && Math.abs(actual.scrollY - expected.y) <= 3;
    }, 'use actual wheel input to pan both axes');
    await settle();
    return until(() => measure(selector), 'record the resting canvas position');
  }
  async function restored(expected, label, selector = mark) {
    let actual;
    try {
      return await until(async () => {
        actual = await measure(selector);
        if (actual?.id === expected.id && actual.zoom === expected.zoom
            && Math.abs(actual.x - expected.x) * actual.width <= 6
            && Math.abs(actual.y - expected.y) * actual.height <= 6) return actual;
      }, label);
    } catch (cause) {
      const saved = await evaluate(`Object.fromEntries(Object.entries(localStorage).filter(([key]) =>
        key.includes(':document-slide:') && key.endsWith(':viewport')))`);
      throw new Error(label + ' geometry ' + JSON.stringify({ expected, actual, saved }), { cause });
    }
  }
  async function selectFile(fileName, id) {
    await hit('switch the editor tab to ' + fileName, name(fileName));
    await until(async () => await activeDocument() === id && await evaluate('Boolean(' + ui(page) + ')'),
      'mount the original native document tab');
  }
  async function switchChat(chat) {
    const session = host.runtime.snapshot().sessions.find(item => item.name === chat);
    assert.ok(session, chat);
    const row = '[data-session=' + JSON.stringify(session.id) + '] .tree-label';
    if (!await evaluate('Boolean(' + ui(row) + ')')) {
      await hit('show sessions on the active workspace rail', '#activity [data-rail-view=sessions]');
    }
    await hit('switch to ' + chat, row);
    await until(async () => await evaluate(ui('[data-window=session] .window-title') + '?.textContent') === chat,
      'activate the independent chat ' + chat);
  }

  const workspace = host.runtime.snapshot().workspaces.find(item => item.path === project);
  assert.ok(workspace);
  const originalChat = 'Desktop fixture session';
  await resize(1580, 940);
  await switchChat(originalChat);
  await hit('show the fixture workspace file tree', '#activity [data-rail-view=files]');
  await hit('choose the fixture workspace', 'select[aria-label="文件工作区"]');
  await valueOf('select[aria-label="文件工作区"]', workspace.id);
  await openOffice(fixture, first);
  const id = await activeDocument();
  const scope = await state(id);
  assert.equal(scope.shared, true);
  assert.equal(scope.path, file);
  assert.equal(scope.sessionId, undefined);
  await toggleMax(false);
  await openOffice(neighbor, first);
  const otherId = await activeDocument();
  assert.notEqual(id, otherId);
  await selectFile(fixture, id);
  if (!await evaluate(ui(reader + ' button[aria-label="单页查看"]') + '?.getAttribute("aria-pressed") === "true"')) {
    await hit('switch to single-slide reading', reader + ' button[aria-label="单页查看"]');
  }

  const before = history(await state(id));
  const source = await projection(id);
  const slideId = source.slides[0].id;
  const shape = source.slides[0].elements.find(item => item.id === '5');
  await setZoom(100);
  const actual = await until(() => measure(), 'measure the unscaled authored outbound marker');
  await setZoom(185);
  await settle();
  const readerAnchor = await pan(.78, .32);
  assert.equal(readerAnchor.id, slideId);
  for (const axis of ['width', 'height']) {
    assert.ok(Math.abs(readerAnchor[axis] / actual[axis] - 1.85) < .003, axis);
    assert.ok(Math.abs(readerAnchor.object[axis] / actual.object[axis] - 1.85) < .006, axis);
    const emu = source.slideSize[axis];
    assert.ok(Math.abs(readerAnchor.object[axis] - readerAnchor[axis] * shape.bounds[axis] / emu) < 2, axis);
  }
  assert.deepEqual(history(await state(id)), before);
  assert.deepEqual(await projection(id), source);
  assert.deepEqual(readFileSync(file), original);
  await shot('checklist-pptx-10-viewport-reader-185-percent');

  await selectFile(neighbor, otherId);
  const otherState = history(await state(otherId));
  await setZoom(163);
  const otherAnchor = await pan(.31, .63, page + ' [data-slide-text-object="slide:2"]');
  assert.deepEqual(readFileSync(otherFile), originalOther);
  assert.deepEqual(history(await state(otherId)), otherState);
  await selectFile(fixture, id);
  const fileRestore = await restored(readerAnchor, 'recover both normalized axes and zoom after switching file tabs');
  await selectFile(neighbor, otherId);
  const otherRestore = await restored(otherAnchor, 'retain the other file’s independent viewport', page + ' [data-slide-text-object="slide:2"]');
  await selectFile(fixture, id);
  await restored(readerAnchor, 'return to the first file viewport');

  await toggleMax(false);
  await settle();
  const beforeChat = await until(() => measure(), 'measure the current reader before a chat tab change');
  await switchChat('Desktop second session');
  if (await evaluate('Boolean(' + ui(name(fixture)) + ')')) {
    await selectFile(fixture, id);
    await restored(beforeChat, 'keep the workspace document viewport in the second chat');
  }
  await switchChat(originalChat);
  if (!await evaluate('Boolean(' + ui(name(fixture)) + ')')) {
    await hit('show the original chat editor dock', '#activity [data-rail-view=editor]');
  }
  await selectFile(fixture, id);
  const chatRestore = await restored(beforeChat, 'keep both normalized axes after switching back to the original chat');
  assert.deepEqual(history(await state(id)), before);
  assert.deepEqual(await projection(id), source);
  assert.deepEqual(readFileSync(file), original);

  await hit('restore the file tree after the chat test', '#activity [data-rail-view=files]');
  await toggleMax(true);
  await settle();
  const beforeEdit = await until(() => measure(), 'measure the reader before entering editor mode');
  await hit('enter native document editing', '.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'open the native editor ribbon');
  const editAnchor = await pan(.38, .69);
  await readable('leave editing to verify the saved reader viewport');
  const readRestore = await restored(beforeEdit, 'keep reading scroll coordinates separate from editing');
  await hit('return to native editing', '.document-mode[aria-label="编辑"]');
  const editRestore = await restored(editAnchor, 'restore the independent editor scroll coordinates');
  assert.deepEqual(editHistory(await state(id)), editHistory(before));
  assert.deepEqual(await projection(id), source);
  assert.deepEqual(readFileSync(file), original);

  const update = await dispatch('document.command', id, { revision: (await state(id)).revision,
    command: { kind: 'presentation.setSlideBackground', slideId, background: { kind: 'solid', color: '#F2EBE5' } } });
  assert.equal(update.dirty, true);
  await until(() => evaluate('getComputedStyle(' + ui(page) + ').backgroundColor === "rgb(242, 235, 229)"'),
    'replace the paper background from the updated native AST');
  const editedViewport = await restored(editAnchor, 'keep viewport through a successful native AST revision');
  assert.deepEqual((await projection(id)).slides[0].elements.find(item => item.id === '5').bounds, shape.bounds);
  assert.deepEqual(readFileSync(file), original);
  await shot('checklist-pptx-10-viewport-after-native-edit');

  await saveDocument();
  const saved = readFileSync(file);
  const oldPackage = unzipSync(original), newPackage = unzipSync(saved);
  assert.deepEqual(Object.keys(newPackage).sort(), Object.keys(oldPackage).sort());
  const changed = Object.keys(oldPackage).filter(part => !Buffer.from(oldPackage[part]).equals(newPackage[part]));
  assert.deepEqual(changed, [source.slides[0].partPath]);
  await reopenSavedOffice(fixture, first);
  const reopenedId = await activeDocument();
  const cold = await projection(reopenedId);
  assert.equal(cold.slides[0].background.fill.color, '#F2EBE5');
  assert.deepEqual(cold.slides[0].elements.find(item => item.id === '5').bounds, shape.bounds);
  await setZoom(185);
  const reopened = await until(() => measure(), 'remeasure the original shape from the reopened native file');
  assert.ok(Math.abs(reopened.object.width - readerAnchor.object.width) < 2);
  assert.ok(Math.abs(reopened.object.height - readerAnchor.object.height) < 2);
  assert.equal((await state(reopenedId)).dirty, false);
  await shot('checklist-pptx-10-viewport-cold-native-reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-10-slide-viewport-native-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-10-slide-viewport-proof.json'), JSON.stringify({
      actual, readerAnchor, fileRestore, otherAnchor, otherRestore, beforeChat, chatRestore,
      beforeEdit, editAnchor, readRestore, editRestore, editedViewport, reopened, rawBounds: shape.bounds,
      changed, originalHistory: before, background: cold.slides[0].background.fill.color,
    }, null, 2) + '\n');
  }
  passed('PPTX-A011', 'PPTX-E078', 'PPTX-U012');
  await toggleMax(false);
}
