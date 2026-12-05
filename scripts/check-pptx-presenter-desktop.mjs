import assert from 'node:assert/strict';
import { once } from 'node:events';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const file = 'pptx-57-handout-paper-slide-fields-and-notes.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const surface = '.slide-surface[data-document-page="1"]';
const presenter = show + ' .office-slide-presenter';
const showCommand = title => ribbon + ` button[aria-label="${title}"]`;
export const pptxPresenterFixtures = [file];

export async function checkPptxPresenterDesktop(context) {
  const { hit, mouseClick, until, call, evaluate, ui, shot, openOffice, resize, activeDocument, host, valueOf,
    saveDocument, reopenSavedOffice, toggleMax, project, savedChecklistSamples, passed, debugHttp } = context;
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
    const audience = await until(async () => (await fetch(debugHttp + '/json/list', { signal:AbortSignal.timeout(3000) })
      .then(response => response.json())).find(page => page.type === 'page' && page.url === 'about:blank' && page.title === 'mokrew 放映'),
      'locate the Electron surface on the selected audience display');
    const socket = new WebSocket(audience.webSocketDebuggerUrl);
    let pixels;
    try {
      await once(socket,'open',{ signal:AbortSignal.timeout(5000) });
      const captured = once(socket,'message',{ signal:AbortSignal.timeout(5000) });
      socket.send(JSON.stringify({ id:1, method:'Page.captureScreenshot', params:{ format:'png' } }));
      const [response] = await captured;
      pixels = Buffer.from(JSON.parse(response.data).result.data,'base64');
    } finally { socket.close() }
    const picture = await loadImage(pixels);
    assert.deepEqual([picture.width,picture.height],[nativeDisplay.width,nativeDisplay.height]);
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
  await mouseClick(show + ' button[aria-label="下一页"]');
  await until(async () => (await titles()).slide === second.id, 'advance the exact native audience slide through presenter controls');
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
