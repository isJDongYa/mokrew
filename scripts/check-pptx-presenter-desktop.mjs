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
import { once } from 'node:events';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const file = 'pptx-57-handout-paper-slide-fields-and-notes.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const surface = '.slide-surface[data-document-page="1"]';
const presenter = show + ' .office-slide-presenter';
const showCommand = title => ribbon + ` button[aria-label="${title}"]`;
export const pptxPresenterFixtures = [file];

export async function capturePptxAudience({ debugHttp, until }) {
  const audience = await until(async () => (await fetch(debugHttp + '/json/list', { signal: AbortSignal.timeout(3000) })
    .then(response => response.json())).find(page => page.type === 'page' && page.url === 'about:blank' && page.title === 'mokrew 放映'),
  'locate the Electron surface on the selected audience display');
  const socket = new WebSocket(audience.webSocketDebuggerUrl);
  try {
    await once(socket, 'open', { signal: AbortSignal.timeout(5000) });
    async function request(id, method, params) {
      const received = once(socket, 'message', { signal: AbortSignal.timeout(5000) });
      socket.send(JSON.stringify({ id, method, params }));
      const [response] = await received;
      const reply = JSON.parse(response.data);
      if (reply.error) throw new Error(reply.error.message);
      return reply.result;
    }
    const { result } = await request(1, 'Runtime.evaluate', { expression: 'window.devicePixelRatio', returnByValue: true });
    const { data } = await request(2, 'Page.captureScreenshot', { format: 'png' });
    return { pixels: Buffer.from(data, 'base64'), scale: result.value, targetId: audience.id };
  } finally { socket.close() }
}

export async function checkPptxPresenterThemeDesktop(context) {
  const { activeDocument, evaluate, hit, host, mouseClick, openOffice, passed, resize, savedChecklistSamples, shot, ui, until } = context;
  const theme = value => applyLiveWorkbenchTheme(context, value);
  const note = presenter + ' .office-presenter-notes p';
  const pagePicker = show + ' select[aria-label="跳转幻灯片"]';
  const start = showCommand('演讲者视图');
  await resize(1536, 944);
  await theme('dark');
  await openOffice(file, surface);
  await hit('edit the presenter theme fixture', '.document-mode[aria-label="编辑"]');
  await hit('keep the second page as the editor origin', '.office-nav [data-slide-number="2"]');
  await until(() => evaluate(`Boolean(${ui('.office-nav [data-slide-number="2"][aria-current="page"]')})`),
    'select the second slide in the editor');
  const id = await activeDocument();
  const editorRevision = (await host.runtime.dispatch('document.status', { id })).revision;
  const deck = (await host.runtime.dispatch('document.preview', { id })).content.presentation;
  const [first, next] = deck.slides.filter(slide => !slide.hidden);
  assert.ok(first.notes.text && next);
  await hit('open the slideshow commands for the presenter', ribbon + ' [role=tab][aria-label="放映"]');
  await evaluate(`(() => {
    const open = window.open.bind(window);
    window.open = (...args) => {
      const child = open(...args);
      if (args[1]?.startsWith('mokrew-presentation-')) window.pptxThemeAudience = child;
      return child;
    };
  })()`);
  await mouseClick(start);
  await until(() => evaluate('Boolean(' + ui('.form-popover select[aria-label="放映屏幕"]') + ')'), 'offer the desktop audience screen choice');
  await mouseClick('.form-popover button[type=submit]');
  const state = () => evaluate(`(() => {
    const dialog = ${ui(show)};
    const notes = ${ui(note)};
    const picker = ${ui(pagePicker)};
    const child = window.pptxThemeAudience?.document;
    if (!dialog || !notes || !picker || !child) return;
    return {
      identity: window.pptxThemePresenter === dialog, notesIdentity: window.pptxThemePresenterNote === notes,
      background: getComputedStyle(dialog).backgroundColor, notesColor: getComputedStyle(notes).color,
      pickerColor: getComputedStyle(picker).backgroundColor, activePage: picker.value,
      audienceSlide: child.querySelector('.office-slideshow-stage')?.dataset.slideId,
      privateNotes: notes.textContent, audienceNotes: Boolean(child.querySelector('.office-presenter-notes')),
      editingSlide: document.querySelector('.office-nav [aria-current="page"]')?.dataset.slideNumber,
      elapsed: ${ui(presenter + ' .office-presenter-timer')}.dateTime,
    };
  })()`);
  await until(async () => (await state())?.audienceSlide === first.id, 'paint the first native audience slide while the presenter is open');
  await evaluate(`window.pptxThemePresenter = ${ui(show)}; window.pptxThemePresenterNote = ${ui(note)};`);
  await evaluate(`window.pptxThemeAudience.document.fonts.ready.then(() => Promise.allSettled(
    Array.from(window.pptxThemeAudience.document.images, img => img.decode())))`);
  const dark = await state();
  assert.equal(dark.privateNotes, first.notes.text);
  assert.equal(dark.audienceNotes, false);
  assert.equal(dark.editingSlide, '2');
  assert.equal(dark.activePage, '0');
  const darkCapture = await capturePptxAudience(context);
  await shot('pptx-ui-038-presenter-live-dark');
  await theme('light');
  const light = await state();
  assert.ok(light.identity && light.notesIdentity);
  for (const property of ['background', 'notesColor', 'pickerColor']) assert.notEqual(light[property], dark[property], property);
  for (const property of ['activePage', 'audienceSlide', 'privateNotes', 'audienceNotes', 'editingSlide']) {
    assert.equal(light[property], dark[property], property);
  }
  assert.ok(Number(light.elapsed.match(/\d+/u)[0]) >= Number(dark.elapsed.match(/\d+/u)[0]));
  await shot('pptx-ui-038-presenter-live-light');
  const lightCapture = await capturePptxAudience(context);
  assert.equal(lightCapture.targetId, darkCapture.targetId);
  assert.deepEqual(lightCapture.pixels, darkCapture.pixels, 'the actual audience window must keep the authored slide appearance');
  await theme('dark');
  assert.equal((await state()).background, dark.background);
  assert.ok((await state()).identity);
  await hit('advance the same presenter after the reversible theme changes', show + ' button[aria-label="下一页"]');
  await until(async () => (await state())?.audienceSlide === next.id, 'the same audience is navigable after switching themes');
  await hit('end the paired view', show + ' button[aria-label="关闭"]');
  await until(() => evaluate(`! ${ui(show)} && window.pptxThemeAudience.closed && document.activeElement === ${ui(start)}`),
    'end the same audience window and restore the presenter launch focus');
  assert.equal(await activeDocument(), id);
  assert.equal((await host.runtime.dispatch('document.status', { id })).revision, editorRevision);
  assert.equal(await evaluate(`${ui('.office-nav [aria-current="page"]')}?.dataset.slideNumber`), '2');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    const hash = value => createHash('sha256').update(value).digest('hex');
    writeFileSync(join(savedChecklistSamples, 'pptx-presenter-live-theme-dark.png'), darkCapture.pixels);
    writeFileSync(join(savedChecklistSamples, 'pptx-presenter-live-theme-light.png'), lightCapture.pixels);
    writeFileSync(join(savedChecklistSamples, 'pptx-presenter-live-theme-proof.json'), JSON.stringify({
      dark, light, editorRevision, audienceDark: hash(darkCapture.pixels), audienceLight: hash(lightCapture.pixels),
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-038 live presenter and unaffected audience');
}

export async function checkPptxPresenterDesktop(context) {
  const { hit, mouseClick, until, call, evaluate, ui, shot, openOffice, resize, activeDocument, host, valueOf,
    saveDocument, reopenSavedOffice, toggleMax, project, savedChecklistSamples, passed } = context;
  const visible = selector => evaluate('Boolean(' + ui(selector) + ')');
  const current = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const edit = async () => {
    await hit('edit the native slideshow fixture', '.document-mode[aria-label="编辑"]');
    await hit('open the Slide show ribbon', ribbon + ' [role=tab][aria-label="放映"]');
  };
  const slideInShow = id => until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(id)),
    'render slide ' + id + ' on the actual slideshow stage');
  const closeShow = async () => {
    await hit('end playback explicitly', show + ' button[aria-label="关闭"]');
    await until(async () => !await visible(show), 'the slideshow closes');
  };
  const slideInEditor = index => '.office-nav [data-slide-number="' + index + '"]';
  const goToEditorSlide = async index => {
    await hit('go to slide ' + index + ' in the editor', slideInEditor(index));
    await until(() => evaluate(ui(slideInEditor(index)) + '?.getAttribute("aria-current") === "page"'),
      'use the authored slide as the playback origin');
  };
  async function verifyBlank(label, name, expected) {
    await hit('turn the slideshow ' + name, show + ' button[aria-label=' + JSON.stringify(label) + ']');
    await until(() => evaluate(ui(stage) + '?.dataset.blank === ' + JSON.stringify(name)), 'the selected screen cover is active');
    const frame = await evaluate(`(() => {
      const bounds = ${ui(stage)}.getBoundingClientRect();
      return { width: innerWidth, height: innerHeight, points: [[.31, .44], [.52, .62]].map(([x,y]) =>
        [bounds.x + bounds.width * x, bounds.y + bounds.height * y]) };
    })()`);
    const screenshot = await call('Page.captureScreenshot', { format: 'png' });
    const image = await loadImage(Buffer.from(screenshot.data, 'base64'));
    const canvas = createCanvas(image.width, image.height);
    const pixels = canvas.getContext('2d');
    pixels.drawImage(image, 0, 0);
    for (const [x, y] of frame.points) {
      const pixel = [...pixels.getImageData(Math.floor(x * image.width / frame.width), Math.floor(y * image.height / frame.height), 1, 1).data];
      assert.deepEqual(pixel, expected, name + ' cover replaces the visible slide pixels');
    }
    await shot('checklist-pptx-presenter-' + name + '-screen');
    await hit('return to the actual slide canvas', show + ' button[aria-label=' + JSON.stringify(label) + ']');
    await until(() => evaluate(ui(stage) + '?.dataset.blank === ""'), 'the same canvas is uncovered');
  }
  await resize(1536, 944);
  await openOffice(file, surface);
  await edit();
  const initial = await current();
  const shown = initial.slides.filter(page => !page.hidden);
  assert.ok(shown.length >= 2);
  const first = shown[0], second = shown[1];
  assert.ok(typeof first.notes.text === 'string' && first.notes.text.trim());
  const initialDocument = await activeDocument();
  const zoom = '.slide-status-tools input[data-zoom]';
  await valueOf(zoom, '111%');
  await until(() => evaluate(`${ui(zoom)}?.value === '111%'`), 'set a distinguishable editor zoom before playback');
  const start = showCommand('从头放映');
  const returned = async () => {
    await until(() => evaluate(`!${ui(show)} && ${ui(slideInEditor(1))}?.getAttribute('aria-current') === 'page'
      && ${ui(zoom)}?.value === '111%' && document.activeElement === ${ui(start)}`),
    'restore the same slide, zoom and launching control focus');
    assert.equal(await activeDocument(), initialDocument);
  };
  await mouseClick(start);
  await slideInShow(first.id);
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', {
    type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27,
  });
  await returned();
  await mouseClick(start);
  await slideInShow(first.id);
  const picker = show + ' select[aria-label="跳转幻灯片"]';
  const last = shown.at(-1);
  await valueOf(picker, String(shown.length - 1));
  await slideInShow(last.id);
  await mouseClick(show + ' button[aria-label="结束放映"]');
  await returned();
  passed('PPTX-015 playback launch, Escape and normal end');
  await hit('start the presentation on the first slide', showCommand('从头放映'));
  await slideInShow(first.id);
  await shot('checklist-pptx-presenter-beginning');
  await closeShow();
  await evaluate(`(() => {
    const open = window.open.bind(window);
    window.open = (...args) => {
      const view = open(...args);
      if (args[1]?.startsWith('mokrew-presentation-')) window.pptxAudienceForTest = view;
      return view;
    };
  })()`);
  await mouseClick(showCommand('演讲者视图'));
  const display = '.form-popover select[aria-label="放映屏幕"]';
  await until(() => visible(display), 'display picker lists native OS screens');
  const displays = await evaluate('window.mokrew.presentationDisplays()');
  assert.ok(displays.length > 0);
  const requestedDisplay = process.env.MOKREW_PPTX_AUDIENCE_DISPLAY;
  const controllerDisplay = displays.find(entry => entry.current);
  if (requestedDisplay) {
    const secondary = displays.find(entry => entry.label === requestedDisplay);
    assert.ok(secondary && controllerDisplay && secondary.id !== controllerDisplay.id, JSON.stringify(displays));
    await valueOf(display, String(secondary.id));
  }
  const selected = await evaluate('Number(' + ui(display) + '.value)');
  const nativeDisplay = displays.find(entry => entry.id === selected);
  assert.ok(nativeDisplay?.width > 0 && nativeDisplay.height > 0);
  await mouseClick('.form-popover button[type=submit]');
  await until(() => visible(presenter + ' .office-presenter-current .slide-surface'), 'show the presenter preview after opening the target window');
  const titles = async () => evaluate(`(() => {
    const current = ${ui(presenter + ' .office-presenter-current')};
    const next = ${ui(presenter + ' .office-presenter-next')};
    const audience = window.pptxAudienceForTest?.document;
    return { current: current?.textContent, next: next?.textContent, audience: audience?.body?.textContent,
      slide: audience?.querySelector('.office-slideshow-stage')?.dataset.slideId, notes: audience?.querySelector('.office-presenter-notes') !== null,
      origins: [[window.screenX, window.screenY], [window.pptxAudienceForTest?.screenX, window.pptxAudienceForTest?.screenY]],
      bounds: [window.pptxAudienceForTest?.outerWidth, window.pptxAudienceForTest?.outerHeight] };
  })()`);
  const opened = await until(async () => { const result = await titles(); return result.slide === first.id && result; },
    'project the actual first slide into the selected native window');
  const visibleText = shape => shape.elements.find(node => node.text?.trim() && node.text !== shape.notes.text)?.text;
  assert.ok(opened.current.includes(visibleText(first)));
  assert.ok(opened.next.includes(visibleText(second)));
  assert.ok(opened.audience.includes(visibleText(first)));
  assert.equal(opened.notes, false);
  assert.ok(!opened.audience.includes(first.notes.text));
  assert.deepEqual(opened.bounds, [nativeDisplay.width, nativeDisplay.height]);
  if (requestedDisplay) {
    assert.notDeepEqual(opened.origins[0], opened.origins[1]);
    assert.equal(nativeDisplay.current, false);
    const { pixels, scale } = await capturePptxAudience(context);
    const picture = await loadImage(pixels);
    assert.deepEqual([picture.width,picture.height],[nativeDisplay.width,nativeDisplay.height].map(side => Math.round(side * scale)));
    const canvas = createCanvas(picture.width,picture.height);
    const graphics = canvas.getContext('2d');
    graphics.drawImage(picture,0,0);
    const rgba = graphics.getImageData(0,0,picture.width,picture.height).data;
    let painted = 0;
    for (let offset=0;offset<rgba.length;offset+=16) {
      if (rgba[offset] > 120 && rgba[offset+1] > 120 && rgba[offset+2] > 120) painted++;
    }
    assert.ok(painted > picture.width*picture.height/25,'paint the authored slide on the target Electron surface');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      writeFileSync(join(savedChecklistSamples,'pptx-57-native-audience-window.png'),pixels);
    }
    console.log('Actual macOS presentation screens', JSON.stringify({ controllerDisplay, nativeDisplay, positions: opened.origins }));
  }
  await until(() => evaluate(ui(presenter + ' .office-presenter-notes p') + '?.textContent === ' + JSON.stringify(first.notes.text)), 'only presenter notes contain the saved text');
  await until(() => evaluate(ui(presenter + ' .office-presenter-timer') + '?.dateTime !== "PT0S"'), 'presenter elapsed timer is moving');
  await shot('checklist-pptx-presenter-current-next-and-notes');
  const authored = await current();
  const before = await host.runtime.dispatch('document.status', { id: await activeDocument() });
  const sha = data => createHash('sha256').update(data).digest('hex');
  const fileHash = sha(readFileSync(join(project, file)));
  const checkPair = async page => {
    const pair = await titles();
    const frame = await evaluate(`(() => {
      const child = window.pptxAudienceForTest;
      return {controller:[innerWidth,innerHeight,visualViewport.scale,devicePixelRatio],
        target:[child.innerWidth,child.innerHeight,child.visualViewport.scale,child.devicePixelRatio],
        notes:${ui(presenter + ' .office-presenter-notes p')}?.textContent};
    })()`);
    assert.ok(pair.current.includes(visibleText(page)) && pair.audience.includes(visibleText(page)));
    assert.equal(pair.slide, page.id);
    assert.equal(pair.notes, false);
    if (page.notes?.text) {
      assert.equal(frame.notes, page.notes.text);
      assert.ok(!pair.audience.includes(frame.notes));
    }
    return {...frame,...pair};
  };
  const samples = [await checkPair(first)];
  await resize(1256,806);
  try {
    await call('Emulation.setDeviceMetricsOverride',{width:1256,height:806,screenWidth:1256,screenHeight:806,deviceScaleFactor:1.25,mobile:false});
    await until(() => evaluate('devicePixelRatio===1.25 && innerWidth===1256'), 'zoom only the controller');
    samples.push(await checkPair(first));
    assert.deepEqual(samples[1].target, samples[0].target);
    assert.notDeepEqual(samples[1].controller, samples[0].controller);
    await shot('presenter-scaled-first');
  } finally {
    await resize(1256,806);
  }
  await mouseClick(show + ' button[aria-label="下一页"]');
  await until(async () => (await titles()).slide === second.id, 'advance the exact native audience slide through presenter controls');
  samples.push(await checkPair(second));
  assert.deepEqual(samples[2].target, samples[0].target);
  assert.deepEqual(await current(),authored);
  assert.equal((await host.runtime.dispatch('document.status', {id:await activeDocument()})).revision,before.revision);
  assert.equal(sha(readFileSync(join(project,file))),fileHash);
  await shot('presenter-second');
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples,'paired-views.json'), JSON.stringify({
      build:sha(readFileSync(join(context.tree,'tree-lock.json'))),file,source:fileHash,samples,revision:before.revision
    },null,2));
  }
  await resize(1536,944);
  if (requestedDisplay) {
    assert.equal((await titles()).notes, false);
    if (second.notes?.text) assert.ok(!(await titles()).audience.includes(second.notes.text));
    passed('PPTX-R066', 'PPTX-V138');
  }
  await closeShow();
  await until(() => evaluate('Boolean(window.pptxAudienceForTest?.closed)'), 'closing the presenter closes the audience window');
  const third = shown[2];
  const afterHidden = shown[3];
  const origin = initial.slides.indexOf(third) + 1;
  assert.equal(initial.slides[origin].hidden, true);
  assert.equal(initial.slides[origin + 1], afterHidden);
  await goToEditorSlide(origin);
  await hit('start playback from the current editor slide', showCommand('从当前页放映'));
  await slideInShow(third.id);
  await shot('checklist-pptx-presenter-from-current');
  await verifyBlank('黑屏', 'black', [0, 0, 0, 255]);
  await verifyBlank('白屏', 'white', [255, 255, 255, 255]);
  await slideInShow(third.id);
  await hit('advance over the authored hidden slide', show + ' button[aria-label="下一页"]');
  await slideInShow(afterHidden.id);
  await closeShow();
  await until(() => evaluate(`Boolean(${ui('.slide-surface[data-document-page="' + origin + '"]:not([hidden])')}) &&
    ${ui(slideInEditor(origin))}?.getAttribute('aria-current') === 'page'`), 'leave playback on the original editor slide');
  await shot('checklist-pptx-presenter-return-to-origin');
  await goToEditorSlide(origin + 1);
  await mouseClick(showCommand('从当前页放映'));
  await slideInShow(initial.slides[origin].id);
  const hiddenNotice = show + ' .office-slideshow-controls [role=status]:not([hidden])';
  assert.equal(await evaluate(ui(hiddenNotice) + '?.textContent'), '隐藏幻灯片');
  await shot('pptx-ui-118-explicit-hidden-slide');
  await mouseClick(show + ' button[aria-label="下一页"]');
  await slideInShow(afterHidden.id);
  assert.equal(await visible(hiddenNotice), false);
  await closeShow();
  await goToEditorSlide(1);
  await hit('start rehearsing without existing automatic advance', showCommand('排练计时'));
  await slideInShow(first.id);
  await evaluate('new Promise(resolve => setTimeout(() => resolve(true), 350))');
  await mouseClick(show + ' button[aria-label="下一页"]');
  await until(() => evaluate(ui(show + ' .office-slideshow-stage') + '?.dataset.slideId === ' + JSON.stringify(second.id)), 'record measured time on the first slide');
  await evaluate('new Promise(resolve => setTimeout(() => resolve(true), 500))');
  await mouseClick(show + ' button[aria-label="应用排练计时"]');
  await until(async () => (await current()).slides.find(page => page.id === first.id).transition?.advanceAfterMs > 0,
    'write rehearsed slide times to the native AST');
  await saveDocument();
  const parts = unzipSync(readFileSync(join(project, file)));
  assert.match(Buffer.from(parts[first.partPath]).toString(), /<p:transition\b[^>]*advTm="\d+"/u);
  assert.match(Buffer.from(parts[second.partPath]).toString(), /<p:transition\b[^>]*advTm="\d+"/u);
  await reopenSavedOffice(file, surface);
  await until(async () => (await current()).slides.find(page => page.id === second.id).transition?.advanceAfterMs > 0,
    'reopen the saved rehearsal timing');
  const authoredDelay = (await current()).slides.find(page => page.id === first.id).transition.advanceAfterMs;
  assert.ok(authoredDelay >= 350);
  await edit();
  await evaluate(`(() => {
    window.pptxTimedSlideEvents = [];
    window.pptxTimedSlideWatch = new MutationObserver(() => {
      const id = ${ui(stage)}?.dataset.slideId;
      if (id && window.pptxTimedSlideEvents.at(-1)?.[0] !== id) window.pptxTimedSlideEvents.push([id, performance.now()]);
    });
    window.pptxTimedSlideWatch.observe(document.body, { childList: true, attributes: true, subtree: true, attributeFilter: ['data-slide-id'] });
  })()`);
  await hit('run the saved rehearsal timings from the beginning', showCommand('从头放映'));
  const events = await until(async () => {
    const changes = await evaluate('window.pptxTimedSlideEvents');
    return changes.length >= 2 && changes;
  }, 'automatically advance to the second requested slide');
  assert.deepEqual(events.slice(0, 2).map(([id]) => id), [first.id, second.id]);
  assert.ok(events[1][1] - events[0][1] >= authoredDelay - 60, JSON.stringify({ authoredDelay, events }));
  await shot('checklist-pptx-presenter-timed-advance-reopened');
  await closeShow();
  const emittedBeforeClose = (await evaluate('window.pptxTimedSlideEvents')).length;
  await evaluate('new Promise(resolve => setTimeout(resolve, ' + (authoredDelay + 100) + '))');
  assert.equal((await evaluate('window.pptxTimedSlideEvents')).length, emittedBeforeClose);
  assert.equal(await visible(show), false);
  await evaluate('window.pptxTimedSlideWatch.disconnect()');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'pptx-57-rehearsal-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-57-timed-advance-reopened.json'), JSON.stringify({ authoredDelay, events }, null, 2) + '\n');
  }
  await toggleMax(false);
  passed('PPTX-R049', 'PPTX-R050', 'PPTX-R052', 'PPTX-R054', 'PPTX-R062', 'PPTX-R063', 'PPTX-R064', 'PPTX-R065',
    'PPTX-R067', 'PPTX-R068', 'PPTX-E310');
}
