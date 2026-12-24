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
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';
import { commitSlideText, selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';

const geometry = 'pptx-18-canvas-geometry-and-groups.pptx';
const protectedDeck = 'regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx';
const contours = 'pptx-43-native-contours-and-fills.pptx';
const lockedText = 'pptx-13-native-text-replacement.pptx';
const lockedTable = 'regressions/xsd-declarations/pptx-v004-44-native-table-conflicting-borders.pptx';
const canvas = page => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const drawing = (id, page = 1) => `${canvas(page)} [data-slide-shape="${id}"]`;
const textObject = id => `${canvas(1)} [data-slide-text-object="slide:${id}"]`;
const ribbon = '.document-ribbon:not([hidden])';
const reader = '.document-reading-controls:not([hidden])';
const button = label => `button[aria-label=${JSON.stringify(label)}]`;
const edit = '.document-mode[aria-label="编辑"]:not([aria-busy])';
const editing = '.document-mode[aria-label="只读"]:not([aria-busy])';
const show = '.office-slideshow[open]';
const undo = '.office-quick-actions ' + button('撤销') + ':not(:disabled)';
const redo = '.office-quick-actions ' + button('重做') + ':not(:disabled)';

export const pptxLockScopeFixtures = [geometry];
export const pptxPermissionChangeFixtures = [protectedDeck];
export const pptxDrawingRestrictionsFixtures = [contours, lockedText, lockedTable];

function input(context) {
  const { call } = context;
  const platform = process.platform === 'darwin' ? 4 : 2;
  return async (key, code, shortcut = false, command) => {
    const fields = { key, code: key.length === 1 ? 'Key' + key.toUpperCase() : key,
      windowsVirtualKeyCode: code, modifiers: shortcut ? platform : 0 };
    await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...fields, ...(command ? { commands: [command] } : {}) });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...fields });
  };
}

function changedParts(before, after) {
  const a = unzipSync(before);
  const b = unzipSync(after);
  assert.deepEqual(Object.keys(a).sort(), Object.keys(b).sort());
  return Object.keys(a).filter(path => !Buffer.from(a[path]).equals(Buffer.from(b[path])));
}

export async function checkPptxLockScopeDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const key = input(context);
  const source = join(project, geometry);
  const initialFile = readFileSync(source);
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const slide = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0];
  const model = async () => {
    const page = await slide();
    return Object.fromEntries(page.elements.filter(shape => ['4', '5'].includes(shape.id)).map(shape => [shape.id, {
      bounds: shape.bounds, locked: Boolean(shape.locks?.noMove), text: shape.text,
    }]));
  };
  const wait = (selector, label) => until(() => evaluate(`Boolean(${ui(selector)})`), label);
  const projected = async () => {
    const current = await status();
    await until(() => evaluate(`${ui(canvas(1))}?.dataset.documentRevision === ${JSON.stringify(String(current.revision))}`),
      'paint the latest document revision on the active canvas');
  };
  const row = id => `.office-slide-object-row[data-slide-object="${id}"]`;
  const lock = row('4') + ' ' + button('锁定对象位置');
  const choose = id => row(id) + ' .office-nav-item';
  const selectPane = async () => {
    await hit('open the View tab', ribbon + ' [role=tab][aria-label="视图"]');
    await hit('open the native Selection pane', ribbon + ' ' + button('选择窗格'));
    await wait(lock, 'show the Intake gate position lock');
  };
  const selected = () => evaluate(`Array.from(${ui(canvas(1))}.querySelectorAll('.office-active-object[data-slide-shape]'), item => item.dataset.slideShape).sort()`);
  const dragStyle = () => evaluate(`['4', '5'].map(id => {
    const object = ${ui(canvas(1))}.querySelector('[data-slide-shape="' + id + '"]');
    return [object.style.left, object.style.top, object.style.translate];
  })`);
  const move = (type, at, modifiers = 0) => call('Input.dispatchMouseEvent', { type, ...at, modifiers,
    button: type === 'mouseMoved' ? 'none' : 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1 });

  await resize(1700, 980);
  await openOffice(geometry, canvas(1));
  await hit('enter native editing', edit);
  await projected();
  const original = await model();
  const originalLayout = (await slide()).layout.partPath;
  await selectPane();
  await mouseClick(lock);
  await wait(lock + '[aria-pressed="true"]', 'lock the original position through its own row');
  await projected();
  assert.deepEqual(await model(), { ...original, '4': { ...original['4'], locked: true } });
  await hit('select the locked drawing via its normal row', choose('4'));
  const second = await mousePoint(choose('5'));
  await move('mousePressed', second, 8);
  await move('mouseReleased', second, 8);
  await until(async () => (await selected()).join() === '4,5', 'select both the locked and movable drawings');
  await until(() => evaluate(`document.querySelector('.office-slide-lock-scope')?.textContent.includes('移动 1 个对象，共选中 2 个')`),
    'explain exactly which members the current drag and keyboard commands move');
  await evaluate(`${ui(drawing('5'))}.focus({ preventScroll: true })`);
  const beforeNudge = await status();
  const locked = await model();
  await key('ArrowRight', 39);
  await until(async () => (await status()).cursor === beforeNudge.cursor + 1, 'keyboard nudge commits only one edit');
  await projected();
  const nudged = await model();
  assert.deepEqual(nudged['4'], locked['4']);
  assert.deepEqual(nudged['5'].bounds, { ...locked['5'].bounds, x: locked['5'].bounds.x + 12700 });
  assert.deepEqual(await selected(), ['4', '5']);

  const press = await evaluate(`(() => {
    const node = ${ui(drawing('5'))};
    const box = node.getBoundingClientRect();
    const x = box.left + box.width * .12;
    const y = box.top + box.height * .75;
    return { x, y, hit: document.elementFromPoint(x, y)?.closest('[data-slide-shape]')?.dataset.slideShape };
  })()`);
  assert.equal(press.hit, '5');
  const start = { x: press.x, y: press.y };
  const end = { x: start.x + 29, y: start.y + 20 };
  const beforeDrag = await status();
  const beforePaint = await dragStyle();
  await move('mousePressed', start);
  await move('mouseMoved', end);
  await until(async () => JSON.stringify((await dragStyle())[1]) !== JSON.stringify(beforePaint[1]), 'preview movement on the movable member');
  assert.deepEqual((await dragStyle())[0], beforePaint[0]);
  assert.equal((await status()).revision, beforeDrag.revision);
  assert.deepEqual(await model(), nudged);
  await shot('pptx-ui-028-mixed-position-lock-drag');
  await move('mouseReleased', end);
  await until(async () => (await status()).cursor === beforeDrag.cursor + 1, 'drop the mixed selection as one history action');
  await projected();
  const dropped = await model();
  assert.deepEqual(dropped['4'], locked['4']);
  assert.ok(dropped['5'].bounds.x > nudged['5'].bounds.x && dropped['5'].bounds.y > nudged['5'].bounds.y);
  assert.deepEqual(await selected(), ['4', '5']);
  await hit('undo the mixed selection move', undo);
  await projected();
  assert.deepEqual(await model(), nudged);
  await hit('redo the mixed selection move', redo);
  await projected();
  assert.deepEqual(await model(), dropped);

  const beforeCopy = await status();
  await evaluate(`${ui(drawing('5'))}.focus({ preventScroll: true })`);
  await key('c', 67, true);
  const copied = await until(async () => {
    const value = await evaluate('navigator.clipboard.readText()');
    return value.includes('Intake gate') && value.includes('Process check') && value;
  }, 'copy includes both position-locked and unlocked drawings');
  assert.equal((await status()).revision, beforeCopy.revision);
  await key('Delete', 46);
  await until(async () => Object.keys(await model()).length === 0, 'position locks allow deleting the two selected drawing identities');
  await projected();
  await hit('undo the selected drawings deletion', undo);
  await projected();
  assert.deepEqual(await model(), dropped);
  await hit('redo the selected drawings deletion', redo);
  await projected();
  assert.deepEqual(await model(), {});
  await hit('restore the selected drawings before saving', undo);
  await projected();
  assert.deepEqual(await model(), dropped);
  assert.deepEqual(readFileSync(source), initialFile);
  await saveDocument();
  assert.deepEqual(changedParts(initialFile, readFileSync(source)), ['ppt/slides/slide1.xml']);
  await reopenSavedOffice(geometry, canvas(1));
  await hit('enter edit mode after closing and reopening the saved copy', edit);
  await projected();
  assert.deepEqual(await model(), dropped);
  assert.equal((await slide()).layout.partPath, originalLayout);
  await hit('open actual playback commands', ribbon + ' [role=tab][aria-label="放映"]');
  await hit('play the same slide after reopening', ribbon + ' ' + button('从当前页放映'));
  await wait(show + ' [data-presentation-shape="5"]', 'render the two original drawing identities during playback');
  const audience = await evaluate(`Array.from(${ui(show)}.querySelectorAll('[data-presentation-shape="4"], [data-presentation-shape="5"]'), item => ({
    id: item.dataset.presentationShape, left: item.style.left, top: item.style.top, text: item.textContent.trim(),
  }))`);
  assert.deepEqual(audience.map(item => [item.id, item.text]), [['4', 'Intake gate'], ['5', 'Process check']]);
  const audienceSurface = await evaluate(`${ui(show + ' .slide-surface')}?.dataset.slideId`);
  assert.equal(audienceSurface, (await slide()).id);
  await shot('pptx-ui-028-mixed-lock-reopened-show');
  await key('Escape', 27);
  if (savedChecklistSamples) {
    copyFileSync(source, join(savedChecklistSamples, 'pptx-18-mixed-lock-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-ui-028-mixed-lock-proof.json'), JSON.stringify({
      original, locked, nudged, dropped, copied, audience, originalLayout,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-028 move scope, clipboard, delete, history, reopened selection and playback');
  await toggleMax(false);
}

export async function checkPptxDrawingRestrictionsDesktop(context) {
  const { activeDocument, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const key = input(context);
  const view = ribbon + ' [role=tab][aria-label="视图"]';
  const row = id => `.office-slide-object-row[data-slide-object="${id}"]`;
  const details = id => row(id) + ' .office-slide-lock-detail';
  const choose = id => row(id) + ' .office-nav-item';
  const width = '.office-slide-geometry-fields input[aria-label="宽（pt）"]';
  const current = () => activeDocument().then(id => host.runtime.dispatch('document.status', { id }));
  const page = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0];
  const shape = async id => (await page()).elements.find(shape => shape.id === id);
  const proof = [];
  const wait = (selector, label) => until(() => evaluate(`Boolean(${ui(selector)})`), label);
  const projected = async () => {
    const { revision } = await current();
    await until(() => evaluate(`${ui(canvas(1))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'paint the current lock state in the editor');
  };
  const ensureEdit = async () => {
    if (await evaluate(`Boolean(${ui(edit)})`)) await hit('activate the unlocked document editor', edit);
    await wait(editing, 'enter the document editor');
    await projected();
  };
  const selectionPane = async id => {
    if (await evaluate(`Boolean(${ui(row(id))})`)) return;
    await hit('open the View tab', view);
    await hit('open the selection pane showing authored restrictions', ribbon + ' ' + button('选择窗格'));
    await wait(row(id), 'paint the authored object row');
  };

  await resize(1700, 1010);
  for (const specimen of [
    { fixture: contours, id: '4', lock: 'noResize', reason: '尺寸已锁定', unlock: '解除尺寸锁定' },
    { fixture: lockedText, id: '4', lock: 'noTextEdit', reason: '文字已锁定', unlock: '解除文字锁定' },
    { fixture: lockedTable, id: '6', lock: 'noSelect', reason: '禁止选择', unlock: '允许选择对象' },
  ]) {
    const { fixture, id, lock, reason, unlock } = specimen;
    const name = basename(fixture);
    const source = join(project, name);
    const original = readFileSync(source);
    await openOffice(name, canvas(1));
    await ensureEdit();
    const initialState = await current();
    const authored = await shape(id);
    assert.equal(authored.locks[lock], true);
    await selectionPane(id);
    assert.match(await evaluate(`${ui(details(id))}?.textContent`), new RegExp(reason, 'u'));
    if (lock === 'noSelect') {
      assert.equal(await evaluate(`${ui(choose(id))}.disabled`), true);
      assert.match(await evaluate(`${ui(choose(id))}.title`), /禁止选择/u);
      assert.ok(await evaluate(`${ui(textObject(id))}?.textContent.includes('Asset')`));
      assert.equal(await evaluate(`Boolean(${ui(drawing(id))})`), false);
      await mouseClick(textObject(id) + ' td');
      await key('F2', 113);
      await key('Delete', 46);
      assert.equal(await evaluate(`Boolean(${ui(slideTextEditor)})`), false);
    } else {
      await mouseClick(choose(id));
      await wait(drawing(id) + '.office-active-object', 'select the native drawing without removing its authored controls');
      if (lock === 'noResize') {
        assert.equal(await evaluate(`Boolean(${ui(drawing(id) + ' .office-slide-resize-handle')})`), false);
        await hit('show the geometry inspector for the selected drawing', ribbon + ' ' + button('属性窗格'));
        await wait(width + ':disabled', 'the authored resize lock disables the width field');
        assert.equal(await evaluate(`${ui(width)}.title`), '对象尺寸已锁定');
        await selectionPane(id);
      } else {
        await evaluate(`${ui(drawing(id))}.focus({ preventScroll: true })`);
        await key('F2', 113);
        assert.equal(await evaluate(`Boolean(${ui(slideTextEditor)})`), false);
      }
    }
    assert.equal((await current()).revision, initialState.revision);
    await shot('pptx-029-author-restriction-' + lock);
    await mouseClick(details(id));
    const action = `[role=menuitem][aria-label=${JSON.stringify(unlock)}]:not(:disabled)`;
    await wait(action, 'offer the specific unlock alongside the visible reason');
    await mouseClick(action);
    await until(async () => !Boolean((await shape(id)).locks?.[lock]), 'clear just the chosen restriction in the native drawing').catch(async cause => {
      const { revision, cursor } = await current();
      const notice = await evaluate('document.querySelector("#notice")?.textContent');
      throw new Error(JSON.stringify({ fixture, lock, revision, cursor, notice, locks: (await shape(id)).locks }), { cause });
    });
    await projected();
    const released = await shape(id);
    const otherLocks = value => Object.fromEntries(Object.entries(value).filter(([key]) => key !== lock));
    assert.deepEqual(otherLocks(released.locks), otherLocks(authored.locks));
    assert.deepEqual(released.bounds, authored.bounds);
    assert.equal(released.text, authored.text);
    assert.equal((await current()).cursor, initialState.cursor + 1);
    await hit('undo only the lock release', undo);
    await projected();
    assert.deepEqual((await shape(id)).locks, authored.locks);
    await hit('redo only the lock release', redo);
    await projected();
    assert.equal(Boolean((await shape(id)).locks?.[lock]), false);
    assert.deepEqual(otherLocks((await shape(id)).locks), otherLocks(released.locks));
    await selectionPane(id);
    await mouseClick(choose(id));
    await wait(drawing(id) + '.office-active-object', 'restore the permitted selection after unlocking');
    if (lock === 'noResize') {
      await wait(drawing(id) + ' .office-slide-resize-handle', 'restore drag-resize handles when size is unlocked');
    } else if (lock === 'noTextEdit') {
      await evaluate(`${ui(drawing(id))}.focus({ preventScroll: true })`);
      await key('F2', 113);
      await wait(drawing(id) + ' ' + slideTextEditor, 'restore actual text input when unlocked');
      await key('Escape', 27);
    } else {
      assert.equal(released.locks.noMove, true);
      assert.equal(released.locks.noResize, true);
    }
    assert.deepEqual(readFileSync(source), original);
    const layout = (await page()).layout.partPath;
    await saveDocument();
    const changed = changedParts(original, readFileSync(source));
    assert.deepEqual(changed, ['ppt/slides/slide1.xml']);
    await reopenSavedOffice(name, canvas(1));
    await ensureEdit();
    const reopened = await shape(id);
    assert.equal(Boolean(reopened.locks?.[lock]), false);
    assert.deepEqual(otherLocks(reopened.locks), otherLocks(released.locks));
    assert.deepEqual((await shape(id)).bounds, authored.bounds);
    assert.equal((await page()).layout.partPath, layout);
    if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, name.replace(/\.pptx$/u, '-lock-reopened.pptx')));
    proof.push({ fixture, id, reason, unlock, original: authored.locks, reopened: reopened.locks, bounds: authored.bounds, layout, changed });
    await toggleMax(false);
  }
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-029-native-drawing-locks.json'), JSON.stringify(proof, null, 2) + '\n');
  passed('PPTX-029 authored size, text and selection locks, individual unlocks, undo, redo and reopened native state');
}

export async function checkPptxPermissionChangeDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf } = context;
  const key = input(context);
  const name = basename(protectedDeck);
  const source = join(project, name);
  const initialFile = readFileSync(source);
  const unlock = '.presentation-modify-unlock-dialog[open]';
  const recovery = button('恢复文字草稿') + ':not([hidden])';
  const menu = label => `[role=menuitem][aria-label=${JSON.stringify(label)}]`;
  const field = drawing('2') + ' ' + slideTextEditor;
  const clipboard = () => evaluate('navigator.clipboard.readText()');
  const status = () => activeDocument().then(id => host.runtime.dispatch('document.status', { id }));
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const title = async () => (await deck()).slides[0].elements.find(shape => shape.id === '2').text;
  const wait = (selector, label) => until(() => evaluate(`Boolean(${ui(selector)})`), label);
  const projected = async () => {
    const revision = String((await status()).revision);
    await until(() => evaluate(`${ui(canvas(1))}?.dataset.documentRevision === ${JSON.stringify(revision)}`), 'paint the current permissions on page one');
  };
  async function startEditing() {
    await hit('request editing on the protected presentation', edit);
    await until(() => evaluate(`Boolean(${ui(unlock)} || ${ui(editing)})`), 'wait for the password prompt or already granted edit mode');
    if (await evaluate(`Boolean(${ui(unlock)})`)) {
      await valueOf(unlock + ' input[type=password]', 'Mokrew 口令🧪 sample');
      await hit('submit the fixture modification credential', unlock + ' ' + button('解锁'));
    }
    await wait(editing, 'show the editable ribbon after the verified permission action');
    await projected();
  }

  await resize(1660, 1010);
  await openOffice(name, canvas(1));
  const id = await activeDocument();
  const readable = await status();
  assert.equal(readable.mode, 'read');
  const original = await title();
  await mouseClick(reader + ' ' + button('按阅读顺序复制'));
  await until(async () => (await clipboard()).includes(original), 'the read-only presentation permits text copying');
  assert.equal((await status()).revision, readable.revision);
  await startEditing();
  await hit('select the real title shape', drawing('2'));
  await evaluate(`${ui(drawing('2'))}.focus({ preventScroll: true })`);
  await key('F2', 113);
  await wait(field, 'enter the inline document title editor');
  await evaluate(selectSlideText(ui(field), original.length));
  const appendix = ' · Shift approval draft';
  await call('Input.insertText', { text: appendix });
  const intended = original + appendix;
  await until(() => evaluate(`${ui(field)}?.textContent.includes(${JSON.stringify(appendix)})`), 'paint a draft without writing it');
  const before = await status();
  assert.equal(await title(), original);
  const revoked = await host.runtime.dispatch('document.mode', { id, edit: false, revision: before.revision });
  assert.equal(revoked.mode, 'read');
  assert.equal(revoked.cursor, before.cursor);
  try {
    await wait(reader + ' ' + button('按阅读顺序复制'), 'reflect the peer read mode while the original inline editor still has focus');
  } catch (error) {
    await shot('pptx-ui-028-stale-writable-editor');
    const stale = await evaluate(`Boolean(${ui(field)} && document.activeElement === ${ui(field)})`);
    throw new Error('Host mode became read; focused inline editor still writable = ' + stale, { cause: error });
  }
  await wait(recovery, 'retain the unsubmitted draft after a peer revokes editing');
  assert.equal(await evaluate(`Boolean(${ui('[data-slide-inline-editor]')})`), false);
  assert.equal(await title(), original);
  assert.equal((await status()).cursor, before.cursor);
  await shot('pptx-ui-028-peer-read-and-draft');
  await hit('open retained draft actions in read mode', recovery);
  await hit('open the document title draft action menu', '.menu [role=menuitem][aria-haspopup="menu"]');
  const restoreInRead = menu('继续编辑');
  await wait(restoreInRead, 'show that continuing edits is unavailable in read mode');
  assert.equal(await evaluate(`${ui(restoreInRead)}.getAttribute('aria-disabled') === 'true' || ${ui(restoreInRead)}.disabled`), true);
  await mouseClick(menu('复制草稿文字'));
  await until(async () => (await clipboard()) === intended, 'the discarded editor surface leaves the exact recoverable text available');

  await startEditing();
  await hit('open the retained draft after the editor becomes available again', recovery);
  await hit('open the recovered title actions', '.menu [role=menuitem][aria-haspopup="menu"]');
  await hit('restore the title draft against the same source', menu('继续编辑'));
  await wait(field, 'mount the draft back on the matching original drawing');
  assert.equal(await evaluate(`${ui(field)}.textContent`), intended);
  await commitSlideText(context);
  await until(async () => (await title()) === intended, 'commit the exact draft only after editing is restored');
  await projected();
  await hit('undo the recovered title edit', undo);
  await until(async () => (await title()) === original, 'undo the committed title');
  await hit('redo the recovered title edit', redo);
  await until(async () => (await title()) === intended, 'redo the committed title');
  await projected();

  const beforeShow = await status();
  assert.equal(beforeShow.dirty, true);
  await hit('open slideshow controls while the recovered edit is unsaved', ribbon + ' [role=tab][aria-label="放映"]');
  await hit('start the real slideshow from the protected presentation', ribbon + ' ' + button('从当前页放映'));
  await wait(show + ' [data-presentation-shape="2"]', 'mount the edited title on the actual show stage');
  assert.equal(await evaluate(`${ui(show + ' [data-presentation-shape="2"]')}.textContent`), intended);
  for (const command of ['a','x','v','z','s']) await key(command, command.toUpperCase().charCodeAt(0), true);
  await key('Delete', 46);
  await key('Backspace', 8);
  assert.equal(await title(), intended);
  assert.equal((await status()).revision, beforeShow.revision);
  assert.equal((await status()).cursor, beforeShow.cursor);
  assert.deepEqual(readFileSync(source), initialFile);
  await key('ArrowRight', 39);
  const slides = (await deck()).slides;
  await wait(show + ` .slide-surface[data-slide-id="${slides[1].id}"]`, 'the same keys still allow show navigation without editing');
  await shot('pptx-ui-028-show-key-boundary');
  await key('Escape', 27);
  await until(() => evaluate(`!${ui(show)}`), 'return to the authoring view without applying show keystrokes');
  assert.equal((await status()).revision, beforeShow.revision);
  await saveDocument();
  const parts = changedParts(initialFile, readFileSync(source));
  assert.deepEqual(parts, ['ppt/slides/slide1.xml']);
  const saved = unzipSync(readFileSync(source));
  assert.match(Buffer.from(saved['ppt/presentation.xml']).toString(), /modifyVerifier/u);
  await reopenSavedOffice(name, canvas(1));
  await projected();
  assert.equal((await status()).mode, 'read');
  assert.equal(await evaluate(`${ui(textObject('2'))}.textContent.trim()`), intended);
  if (savedChecklistSamples) {
    copyFileSync(source, join(savedChecklistSamples, 'pptx-ui-028-permission-change-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-ui-028-permission-change-proof.json'), JSON.stringify({
      readModeRevision: before.revision, revokedRevision: revoked.revision, original, intended, parts,
      showRevision: beforeShow.revision, cursorInShow: beforeShow.cursor, reopenedMode: (await status()).mode,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-028 peer permission change, retained draft, read copying, and protected slideshow edit keys');
  await toggleMax(false);
}
