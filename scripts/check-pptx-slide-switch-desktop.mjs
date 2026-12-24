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
import { commitSlideText, selectSlideText } from './check-pptx-text-input.mjs';

const geometry = 'pptx-18-canvas-geometry-and-groups.pptx';
const cropFixture = 'pptx-23-picture-editing-and-shared-assets.pptx';
const mediaFixture = 'pptx-55-audio-video-captions.pptx';
const paper = number => `.document-body .slide-surface[data-document-page="${number}"]`;
const nav = number => `.office-nav button[data-slide-number="${number}"]`;
const shape = (page, id) => paper(page) + ` [data-slide-shape="${id}"]`;
const readout = '.office-slide-gesture-readout';
const button = caption => `button[aria-label="${caption}"]`;

export const pptxSlideSwitchFixtures = [geometry];
export const pptxSlideSwitchCropFixtures = [cropFixture];
export const pptxSlideSwitchMediaFixtures = [mediaFixture];

function slideSwitchDriver(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, resize, ui, until } = context;
  const continuous = '.slide-status-tools ' + button('连续查看');
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const view = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  const ready = async page => {
    const { revision } = await status();
    await until(() => evaluate(`Boolean(${ui(nav(page) + '[aria-current="page"]')}) &&
      ${ui(paper(page))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`), 'paint the active native slide ' + page);
    await settle();
  };
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const focus = selector => evaluate(`${ui(selector)}.focus({ preventScroll: true })`);
  const navigate = async page => {
    await focus(nav(page));
    // Enter on the current thumbnail inserts a page. Only activate another
    // thumbnail when the scenario actually navigates away.
    if (!await evaluate(ui(nav(page)) + '.getAttribute("aria-current") === "page"')) await key('Enter', 13);
    await ready(page);
  };
  const mouse = (type, at) => call('Input.dispatchMouseEvent', {
    type, ...at, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1,
  });
  const selected = () => evaluate(`[...document.querySelectorAll('.document-body [data-slide-shape].office-active-object')]
    .map(node => [node.closest('.slide-surface').dataset.slideId, node.dataset.slideShape])`);
  const start = async file => {
    await resize(1660, 980);
    await openOffice(file, paper(1));
    await hit('enter the native slide editing view', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'settle the editor');
    await hit('keep the old rendered canvas mounted during navigation', continuous);
    await hit('fit the current slide for pointer gestures', '.slide-status-tools ' + button('适应整页'));
    await navigate(1);
  };
  return { status, view, settle, ready, key, focus, navigate, mouse, selected, start };
}

export async function checkPptxSlideSwitchDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, passed, project, reopenSavedOffice,
    saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { focus, key, mouse, navigate, ready, selected, settle, start, status, view } = slideSwitchDriver(context);
  const canvas = '.document-body';
  const first = shape(1, '4');
  const ribbon = '.document-ribbon';
  const file = join(project, geometry);
  const originalPackage = unzipSync(readFileSync(file));
  await start(geometry);
  const original = await view();
  const base = await status();
  const noWrite = async () => {
    const current = await status();
    assert.deepEqual([current.revision, current.cursor, current.dirty], [base.revision, base.cursor, base.dirty]);
    assert.deepEqual((await view()).slides.map(slide => slide.elements), original.slides.map(slide => slide.elements));
  };

  await hit('select the authored drawing whose right edge will be dragged', first);
  await focus(first);
  const handle = first + ' button[data-direction="e"]';
  const point = await mousePoint(handle);
  const before = await evaluate(`${ui(first)}.style.width`);
  await evaluate(`(() => {
    const node = ${ui(first)}, grip = ${ui(handle)};
    const state = window.pptxSlideSwitch = { node, grip };
    grip.addEventListener('pointerdown', event => {
      state.pointerId = event.pointerId;
      state.realPointer = event.isTrusted;
    }, { capture: true, once: true });
  })()`);
  const to = { x: point.x + 47, y: point.y };
  const inspectResize = () => evaluate(`(() => {
    const { node, grip, pointerId, realPointer } = window.pptxSlideSwitch;
    return { width: node.style.width, mounted: node === ${ui(first)}, captured: grip.hasPointerCapture(pointerId),
      readout: Boolean(${ui(readout)}), realPointer, oldFocus: node.closest('.slide-surface').contains(document.activeElement) };
  })()`);
  let during, departure;
  await mouse('mousePressed', point);
  try {
    await mouse('mouseMoved', to);
    during = await until(async () => {
      const measured = await inspectResize();
      return measured.width !== before && measured.readout && measured.captured && measured;
    }, 'keep the real, uncommitted resize running while the pointer is held');
    assert.equal(during.realPointer, true);
    await noWrite();
    await key('PageDown', 34);
    await ready(2);
    departure = await inspectResize();
    assert.deepEqual(departure, { width: before, mounted: true, captured: false, readout: false, realPointer: true, oldFocus: false });
    assert.deepEqual(await selected(), []);
    await noWrite();
    await shot('pptx-014-page-two-before-releasing-resize');
  } finally {
    await mouse('mouseReleased', to);
  }
  await settle();
  await noWrite();
  await navigate(1);
  assert.deepEqual(await selected(), [[original.slides[0].id, '4']]);
  assert.equal(await evaluate(`Boolean(${ui(canvas + ' [data-slide-inline-editor]')})`), false);

  const traces = [];
  async function interrupt(kind, point, delta, visible, cleared) {
    const end = { x: point.x + delta[0], y: point.y + delta[1] };
    await mouse('mousePressed', point);
    try {
      await mouse('mouseMoved', end);
      await until(() => evaluate(visible), 'paint the uncommitted ' + kind);
      await navigate(2);
      assert.equal(await evaluate(cleared), true, kind + ' must be cleared before releasing the real pointer');
      assert.deepEqual(await selected(), []);
      await noWrite();
    } finally {
      await mouse('mouseReleased', end);
    }
    await settle();
    await noWrite();
    traces.push({ kind, point, end });
    await navigate(1);
  }
  const transform = await evaluate(`${ui(first)}.style.transform`);
  await interrupt('rotation', await mousePoint(first + ' > .office-slide-rotate-handle'), [45, 12],
    `Boolean(${ui(readout)}) && ${ui(first)}.style.transform !== ${JSON.stringify(transform)}`,
    `!${ui(readout)} && ${ui(first)}.style.transform === ${JSON.stringify(transform)}`);
  const empty = () => evaluate(`(() => {
    const paper = ${ui(paper(1))};
    const rect = paper.getBoundingClientRect();
    for (const y of [.4, .64, .75, .38]) for (const x of [.52, .38, .65, .19]) {
      const point = { x: rect.left + x * rect.width, y: rect.top + y * rect.height };
      if (document.elementFromPoint(point.x, point.y) === paper) return point;
    }
    throw new Error('No unobscured slide background point for the current tool');
  })()`);
  const marquee = paper(1) + ' > .office-slide-marquee';
  await interrupt('selection marquee', await empty(), [36, 26], `Boolean(${ui(marquee)})`,
    `!${ui(marquee)} && !document.querySelector('[data-slide-marquee-active], [data-slide-marquee-candidate]')`);
  const insert = ribbon + ' [role=tab][aria-label="插入"]';
  const preset = canvas + '[data-slide-draw-tool="preset"]';
  await hit('open Insert for native shape drawing', insert);
  await hit('open the preset library', ribbon + ' ' + button('形状'));
  await hit('arm a rectangle placement', '[role=menuitem][aria-label="矩形"]');
  await interrupt('uncommitted rectangle', await empty(), [60, 30],
    `Boolean(${ui(preset)} && ${ui(marquee)})`, `!${ui(preset)} && !${ui(marquee)}`);
  assert.deepEqual(await selected(), [[original.slides[0].id, '4']]);

  const item = async () => (await view()).slides[0].elements.find(shape => shape.id === '4');
  const earlier = await item();
  const editor = first + ' [data-slide-inline-editor]';
  await focus(first);
  await key('F2', 113);
  await until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'enter existing text from the restored object');
  await call('Input.insertText', { text: ' ✓' });
  const text = await evaluate(`${ui(editor)}.textContent`);
  assert.equal(text, earlier.text + ' ✓');
  assert.equal((await status()).cursor, base.cursor);
  await mouseClick(nav(2));
  await until(async () => (await item()).text === text, 'commit confirmed local text to its source slide while navigating');
  await ready(2);
  assert.deepEqual((await view()).slides[1].elements, original.slides[1].elements);
  assert.equal(await evaluate(`Boolean(${ui(editor)})`), false);
  await navigate(1);
  assert.deepEqual(await selected(), [[original.slides[0].id, '4']]);
  const history = async (label, condition, page = 1) => {
    await hit(label, '.office-quick-actions ' + button(label) + ':not(:disabled)');
    await until(condition, 'replay the native change for ' + label);
    await ready(page);
  };
  await history('撤销', async () => (await item()).text === earlier.text);
  await history('重做', async () => (await item()).text === text);
  await hit('remember the visible object before leaving', first);
  await navigate(2);
  const beforeHide = await status();
  await host.runtime.dispatch('document.command', { id: await activeDocument(), revision: beforeHide.revision, command: {
    kind: 'presentation.setShapeHidden', slideId: original.slides[0].id, shapeId: '4', hidden: true,
  } });
  await ready(2);
  await navigate(1);
  assert.equal(await evaluate(`Boolean(${ui(first)})`), false);
  assert.deepEqual(await selected(), []);
  await shot('pptx-014-hidden-stale-target-is-not-restored');
  await history('撤销', async () => !(await item()).hidden);
  await history('重做', async () => (await item()).hidden === true);
  await history('撤销', async () => !(await item()).hidden);
  await saveDocument();
  const persisted = unzipSync(readFileSync(file));
  assert.deepEqual(Object.keys(persisted).sort(), Object.keys(originalPackage).sort());
  assert.deepEqual(Object.keys(persisted).filter(part => !Buffer.from(persisted[part]).equals(originalPackage[part])),
    [original.slides[0].partPath]);
  await reopenSavedOffice(geometry, paper(1));
  assert.equal((await item()).text, text);
  await hit('return to the native slide editor', '.document-mode[aria-label="编辑"]');
  await ready(1);
  await hit('display the slideshow commands', ribbon + ' [role=tab][aria-label="放映"]');
  await mouseClick(ribbon + ' ' + button('从头放映'));
  const show = '.office-slideshow[open]';
  await until(() => evaluate(`${ui(show + ' [data-presentation-shape="4"]')}?.textContent === ${JSON.stringify(text)}`),
    'display the committed original-slide text in actual playback');
  await shot('pptx-014-source-slide-text-after-native-reopen');
  await hit('close the actual slideshow', show + ' ' + button('关闭'));
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'slide-switch-natively-reopened.pptx'));
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'slide-switch-gesture-proof.json'),
    JSON.stringify({ source: original.slides[0].id, destination: original.slides[1].id, revision: base.revision,
      before, during, departure, otherGestures: traces, committedSourceText: text }, null, 2));
  passed('PPTX-014 interrupted canvas gestures, matching source text, valid restored object and native reopened playback');
}

export async function checkPptxSlideSwitchCropDesktop(context) {
  const { evaluate, hit, mousePoint, passed, savedChecklistSamples, shot, ui, until } = context;
  const { mouse, navigate, selected, settle, start, status, view } = slideSwitchDriver(context);
  await start(cropFixture);
  const original = await view();
  const target = original.slides[0].elements.find(item => item.name === 'Gauge original');
  assert.ok(target);
  const picture = shape(1, target.id);
  const overlay = picture + ' .office-slide-crop-box';
  const controls = '.office-slide-quick-tools[aria-label="图片裁剪操作"]';
  await hit('select the rotated native picture', picture);
  await hit('open native picture tools', '.document-ribbon [role=tab][aria-label="图片工具"]');
  await hit('enter the live canvas crop overlay', '.document-ribbon button[aria-label="在画布上裁剪"]:not(:disabled)');
  const handle = overlay + ' button[data-x="right"][data-y="center"]';
  const point = await mousePoint(handle);
  const end = { x: point.x - 23, y: point.y + 18 };
  const before = await status();
  await mouse('mousePressed', point);
  let change;
  try {
    await mouse('mouseMoved', end);
    change = await until(() => evaluate(`${ui(readout)}?.textContent`), 'repaint the crop in place before navigation');
    await navigate(2);
    assert.deepEqual(await selected(), []);
    assert.equal(await evaluate(`Boolean(${ui(picture)} && !${ui(overlay)} && !${ui(controls)} && !${ui(readout)})`), true);
    await shot('pptx-014-live-crop-cleared-on-page-switch');
  } finally {
    await mouse('mouseReleased', end);
  }
  await settle();
  await navigate(1);
  assert.deepEqual(await selected(), [[original.slides[0].id, target.id]]);
  assert.equal(await evaluate(`Boolean(${ui(overlay)})`), false);
  assert.deepEqual((await view()).slides[0].elements.find(item => item.id === target.id), target);
  const after = await status();
  assert.deepEqual([after.revision, after.cursor, after.dirty], [before.revision, before.cursor, before.dirty]);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'slide-switch-crop-proof.json'),
    JSON.stringify({ slide: original.slides[0].id, picture: target.id, revision: before.revision, liveReadout: change, originalCrop: target.crop }, null, 2));
  passed('PPTX-014 page switch releases live crop tools and preserves the original native picture');
}

export async function checkPptxSlideSwitchMediaDesktop(context) {
  const { evaluate, mouseClick, passed, savedChecklistSamples, shot, ui, until } = context;
  const { navigate, settle, start, status, view } = slideSwitchDriver(context);
  await start(mediaFixture);
  const original = await view();
  const video = original.slides[0].elements.find(item => item.type === 'video');
  assert.ok(video?.resourceId);
  const frame = shape(1, video.id) + ' .office-slide-media-frame';
  const play = frame + ' ' + button('播放媒体');
  const player = frame + ' video';
  const canvasInput = () => evaluate(`(() => {
    const surface = ${ui(frame)}.closest('.slide-surface');
    return { selected: [...surface.querySelectorAll('.office-active-object[data-slide-shape]')]
      .map(node => node.dataset.slideShape), drawing: Boolean(surface.querySelector('.office-slide-marquee, [data-slide-inline-editor]')),
      dragging: Boolean(document.querySelector('.office-slide-gesture-readout')) };
  })()`);
  const base = await status();
  const priorInput = await canvasInput();
  const beforePoster = await evaluate(`${ui(frame + ' img')}?.getAttribute('src')`);
  await evaluate(`(() => {
    const fetch = window.fetch;
    const probe = window.pptxPageMedia = { requests: [], restore() { window.fetch = fetch; probe.release?.(); } };
    window.fetch = async (url, init) => {
      const action = url === '/api/action' && typeof init?.body === 'string' && JSON.parse(init.body);
      if (action?.action !== 'document.resource' || action.args.resource !== ${JSON.stringify(video.resourceId.replace(/^echo-resource:/u, ''))})
        return fetch(url, init);
      probe.requests.push(action.args.revision);
      const result = await fetch(url, init);
      if (probe.requests.length > 1) return result;
      return new Promise(resolve => { probe.release = () => { probe.released = true; resolve(result); }; });
    };
  })()`);
  let measured;
  let mediaInput;
  try {
    await mouseClick(play);
    await until(() => evaluate('Boolean(window.pptxPageMedia.release)'), 'hold the real previous-page video bytes in transit');
    mediaInput = await canvasInput();
    assert.deepEqual(mediaInput, priorInput, 'the media button alone consumes the physical press');
    await navigate(2);
    await evaluate('window.pptxPageMedia.release()');
    await settle();
    assert.equal(await evaluate(`Boolean(${ui(frame)} && !${ui(player)}) && !${ui(play)}.disabled`), true);
    assert.equal(await evaluate(`document.activeElement === ${ui(nav(2))}`), true);
    await navigate(1);
    assert.equal(await evaluate(`${ui(frame + ' img')}.getAttribute('src')`), beforePoster);
    await mouseClick(play);
    await until(() => evaluate(`${ui(player)}?.videoWidth > 0 && ${ui(player)}.currentTime > .05`),
      'play the native media only after returning to its own slide');
    await evaluate(`window.pptxPageMedia.player = ${ui(player)}`);
    await shot('pptx-014-native-media-on-its-source-slide');
    await navigate(2);
    measured = await evaluate(`(() => {
      const probe = window.pptxPageMedia;
      return { requests: probe.requests, paused: probe.player.paused, mounted: probe.player.isConnected,
        playerSource: probe.player.hasAttribute('src'), sourcePoster: ${ui(frame + ' img')}.getAttribute('src') === ${JSON.stringify(beforePoster)},
        hasPlay: !${ui(play)}.disabled };
    })()`);
    assert.deepEqual(measured, { requests: [base.revision], paused: true, mounted: false, playerSource: false, sourcePoster: true, hasPlay: true });
    assert.equal((await status()).revision, base.revision);
  } finally {
    await evaluate('window.pptxPageMedia?.restore(); delete window.pptxPageMedia');
  }
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'slide-switch-media-proof.json'),
    JSON.stringify({ source: original.slides[0].id, target: original.slides[1].id, revision: base.revision,
      priorInput, mediaInput, ...measured }, null, 2));
  passed('PPTX-UI-002 the media control receives the press without starting canvas selection, drag or text editing');
  passed('PPTX-014 continuous editor ignores late media after leaving, and releases a native player on the next page switch');
}

export async function checkPptxModeSwitchDesktop(context) {
  const { activeDocument, call, evaluate, hit, mouseClick, passed, project, reopenSavedOffice, saveDocument,
    savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { focus, key, mouse, navigate, ready, selected, settle, start, status, view } = slideSwitchDriver(context);
  const first = shape(1, '4');
  const edit = '.document-mode[aria-label="编辑"]';
  const read = '.document-mode[aria-label="只读"]';
  const editor = first + ' [data-slide-inline-editor]';
  const file = join(project, geometry);
  await start(geometry);
  const id = await activeDocument();
  const source = (await view()).slides[0];
  const item = async () => (await view()).slides[0].elements.find(item => item.id === '4');
  const original = await item();
  await hit('select the native shape before typing', first);
  await focus(first);
  await key('F2', 113);
  await until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'edit the shape in place');
  await call('Input.insertText', { text: ' ✓' });
  await commitSlideText(context);
  const value = original.text + ' ✓';
  await until(async () => (await item()).text === value, 'commit the first unsaved native text change');
  await ready(1);
  const baseline = await status();
  assert.equal(baseline.dirty, true);
  await hit('select the revised shape for resizing', first);
  const grip = first + ' button[data-direction="e"]';
  const point = await context.mousePoint(grip);
  const end = { x: point.x + 48, y: point.y };
  const width = await evaluate(`${ui(first)}.style.width`);
  await evaluate(`(() => {
    const fetch = window.fetch;
    const state = window.pptxModeHold = { restore() { window.fetch = fetch; state.release?.(); } };
    window.fetch = async (url, init) => {
      const action = url === '/api/action' && typeof init?.body === 'string' && JSON.parse(init.body);
      if (action?.action === 'document.mode' && action.args.id === ${JSON.stringify(id)} && !action.args.edit) {
        await new Promise(resolve => { state.release = resolve; });
      }
      return fetch(url, init);
    };
  })()`);
  await mouse('mousePressed', point);
  let cancelled;
  try {
    try {
      await mouse('mouseMoved', end);
      await until(() => evaluate(`Boolean(${ui(readout)}) && ${ui(first)}.style.width !== ${JSON.stringify(width)}`),
        'start an uncommitted pointer resize before changing modes');
      await hit('request read mode before releasing the mouse', read);
      await until(() => evaluate('Boolean(window.pptxModeHold.release)'), 'hold the native mode request at the client boundary');
      cancelled = await evaluate(`({ width: ${ui(first)}.style.width, preview: Boolean(${ui(readout)}),
        busy: ${ui(read)}.getAttribute('aria-busy') })`);
      assert.deepEqual(cancelled, { width, preview: false, busy: 'true' });
      assert.equal((await status()).mode, 'edit');
    } finally {
      await mouse('mouseReleased', end);
    }
    await settle();
    assert.equal((await status()).cursor, baseline.cursor);
    assert.deepEqual((await item()).bounds, original.bounds);
  } finally {
    await evaluate('window.pptxModeHold?.restore(); delete window.pptxModeHold;');
  }
  await until(() => evaluate(`Boolean(${ui(edit + ':not([aria-busy])')})`), 'enter read mode with the same unsaved revision');
  assert.equal(await activeDocument(), id);
  assert.equal((await status()).cursor, baseline.cursor);
  assert.equal((await status()).dirty, true);
  const reader = '.document-reading-controls:not([hidden])';
  await evaluate(`Object.defineProperty(navigator, 'clipboard', { configurable: true,
    value: { writeText: async text => { window.pptxModeCopiedText = text; } } })`);
  try {
    await mouseClick(reader + ' ' + button('按阅读顺序复制'));
    await until(() => evaluate(`window.pptxModeCopiedText?.includes(${JSON.stringify(value)})`), 'copy the unsaved native text from reader mode');
  } finally {
    await evaluate('delete navigator.clipboard; delete window.pptxModeCopiedText;');
  }
  const show = '.office-slideshow[open]';
  await mouseClick(reader + ' ' + button('从当前页放映'));
  await until(() => evaluate(`${ui(show + ' .office-slideshow-stage')}?.dataset.slideId === ${JSON.stringify(source.id)} &&
    ${ui(show + ' [data-presentation-shape="4"]')}?.textContent === ${JSON.stringify(value)}`),
  'present the active slide and its unsaved text directly in read mode');
  await shot('pptx-ui-037-real-show-from-the-reader');
  await hit('close the reader slideshow', show + ' ' + button('关闭'));
  assert.equal(await activeDocument(), id);
  assert.equal((await status()).cursor, baseline.cursor);
  await valueOf(reader + ' input[aria-label="页码"]', '2');
  const second = (await view()).slides[1].id;
  await until(() => evaluate(`${ui(paper(2))}?.dataset.slideId === ${JSON.stringify(second)}`), 'view page two in the same tab');
  await hit('edit the page currently open in the reader', edit);
  await until(() => evaluate(`Boolean(${ui(read + ':not([aria-busy])')})`), 'finish restoring editing mode');
  await ready(2);
  assert.equal(await activeDocument(), id);
  assert.deepEqual(await selected(), []);
  await navigate(1);
  await hit('select the original writable text shape again', first);
  await focus(first);
  await key('F2', 113);
  await until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'place the editor in the same shape again');
  await evaluate(selectSlideText(ui(editor), 0, 4));
  const textRange = value.slice(0, 4);
  await until(() => evaluate(`window.getSelection().toString() === ${JSON.stringify(textRange)}`), 'select an existing logical text range');
  await hit('switch the selected text to read mode', read);
  await until(() => evaluate(`Boolean(${ui(edit + ':not([aria-busy])')})`), 'finish reading the selected source page');
  await hit('return to edit on the same page', edit);
  await until(() => evaluate(`Boolean(${ui(read + ':not([aria-busy])')})`), 'finish returning to the original editing surface');
  await ready(1);
  assert.deepEqual(await selected(), [[source.id, '4']]);
  await focus(first);
  await key('F2', 113);
  await until(() => evaluate(`document.activeElement === ${ui(editor)} && window.getSelection().toString() === ${JSON.stringify(textRange)}`),
    'restore the originally selected character range');
  await shot('pptx-ui-037-text-range-after-mode-return');
  await key('Escape', 27);
  await until(() => evaluate(`!${ui(editor)}`), 'leave the restored local text editor');
  for (const [label, expected] of [['撤销', original.text], ['重做', value]]) {
    await hit(label, '.office-quick-actions ' + button(label) + ':not(:disabled)');
    await until(async () => (await item()).text === expected, 'replay the genuine text edit across the mode changes');
    await ready(1);
  }
  await saveDocument();
  await reopenSavedOffice(geometry, paper(1));
  assert.equal((await item()).text, value);
  assert.deepEqual((await item()).bounds, original.bounds);
  await hit('prepare the saved slide for native playback', edit);
  await ready(1);
  await hit('open the actual slideshow commands', '.document-ribbon [role=tab][aria-label="放映"]');
  await hit('play the saved slide', '.document-ribbon ' + button('从头放映'));
  await until(() => evaluate(`${ui(show + ' [data-presentation-shape="4"]')}?.textContent === ${JSON.stringify(value)}`),
    'show the text from before the edit/read/ edit switches');
  await hit('close the native slideshow', show + ' ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'mode-switch-natively-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'mode-switch-proof.json'), JSON.stringify({
      cancelled, revision: baseline.revision, activePageThroughReader: second, restoredShape: '4', restoredTextRange: textRange,
    }, null, 2));
  }
  passed('PPTX-UI-037 reader/editor switch releases in-flight pointer work, preserves the currently viewed page, and restores a valid text range');
}
