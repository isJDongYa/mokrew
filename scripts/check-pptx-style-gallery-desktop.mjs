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
import { join, posix } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const transitions = 'pptx-47-transition-directions-and-morph.pptx';
const layouts = 'pptx-31-native-chart-workbooks-and-series-ranges.pptx';
export const pptxStyleGalleryFixtures = [transitions];
export const pptxLayoutGalleryFixtures = [layouts];
const ribbon = '.document-ribbon:not([hidden]) ';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const panel = '.office-slide-transition-gallery';
const layoutPanel = '.office-slide-layout-picker:not([hidden])';
const choice = type => panel + ' [data-transition-choice=' + JSON.stringify(type) + ']';
const stage = '.office-slideshow[open]';
const gallery = ' .office-slide-style-gallery';
const paper = page => '.office-center .document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';

export async function checkPptxStyleGalleryDesktop(context) {
  const { call, evaluate, hit, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { deck, history, mouse, nextFrame, open, status, tab, wait } = pptxGuideDesktopDriver(context);
  const type = page => page.transition?.type ?? 'none';
  const native = async () => (await deck()).slides.map(page => ({
    type: type(page), timing: [page.transition?.durationMs, page.transition?.advanceOnClick, page.transition?.advanceAfterMs],
    layout: page.layout?.partPath,
  }));
  const key = async (key, code) => {
    for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code });
  };
  const selectTab = async (page, modifiers = 0) => {
    const selector = '.office-nav [data-slide-number="' + page + '"]';
    const point = await mousePoint(selector);
    await mouse('mousePressed', point, modifiers);
    await mouse('mouseReleased', point, modifiers);
  };
  const current = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const same = (read, expected, label) => until(async () => JSON.stringify(await read()) === JSON.stringify(expected), label);
  const zip = name => unzipSync(readFileSync(join(project, name)));
  const differences = (source, after) => Object.keys(source).filter(part => !after[part] || !Buffer.from(source[part]).equals(after[part])).sort();

  await resize(1540, 660);
  const sourceTransitions = zip(transitions);
  await open(transitions);
  const before = await native();
  assert.deepEqual(before.map(page => page.type), ['push','push','morph','cut']);
  await selectTab(1);
  await selectTab(3,8);
  await tab('切换');
  const initial = await status();
  await mouseClick(ribbon + button('切换图库'));
  const mixed = panel + ' .office-slide-gallery-mixed';
  await wait(mixed, 'show the mixed transition style across distinctly authored thumbnails');
  assert.match(await evaluate(`${ui(mixed)}.textContent`), /样式不同/u);
  assert.equal(await evaluate(`${ui(panel)}.querySelectorAll('[aria-pressed="true"]').length`), 0);
  assert.equal(await current(choice('pull')), false);
  const more = panel + ' ' + button('展开更多样式');
  await mouseClick(more);
  await until(() => current(choice('pull')), 'reveal the additional transition thumbnails');
  const state = await evaluate(`(() => {
    const grid = ${ui(panel + gallery)}, doc = ${ui('.office-center .document-body')};
    return { scrollable:grid.scrollHeight - grid.clientHeight, paperScroll:doc.scrollTop,
      previews:[...grid.querySelectorAll('.office-slide-transition-sample-frame')].map(tile => {
        const { width,height } = tile.getBoundingClientRect();
        return { width,height };
      }) };
  })()`);
  assert.ok(state.scrollable > 1);
  assert.ok(state.previews.every(card => Math.abs(card.width / card.height - 16 / 9) < .07));
  const first = await mousePoint(choice('wipe'));
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...first });
  await until(() => evaluate(`Boolean(${ui(choice('wipe') + ' .office-slide-transition-sample')}?.getAnimations().length)`),
    'play a visual transition thumbnail while hovering');
  const gridPoint = await mousePoint(choice('wipe'));
  await call('Input.dispatchMouseEvent', { type:'mouseWheel', ...gridPoint, deltaX:0, deltaY:270 });
  const scrolled = await until(() => evaluate(`${ui(panel + gallery)}.scrollTop`), 'scroll the expanded gallery independently');
  assert.equal(await evaluate(`${ui('.office-center .document-body')}.scrollTop`), state.paperScroll);
  assert.equal((await status()).revision, initial.revision);
  assert.deepEqual(await native(),before);
  await shot('pptx-ui-020-mixed-and-expanded-transitions');
  await evaluate(ui(choice('cover')) + '.scrollIntoView({ block: "nearest" })');
  await mouseClick(choice('cover'));
  const applied = before.map((page,index) => index < 3 ? { ...page,type:'cover' } : page);
  await same(native,applied,'write the new shared transition to all and only selected slides');
  assert.equal((await status()).cursor, initial.cursor + 1);
  await history('撤销');
  await same(native,before,'undo the mixed transition change as a single batch');
  await history('重做');
  await same(native,applied,'redo the shared selection change as one mutation');
  await saveDocument();
  const transitionParts = differences(sourceTransitions,zip(transitions));
  assert.deepEqual(transitionParts,['ppt/slides/slide1.xml','ppt/slides/slide2.xml','ppt/slides/slide3.xml']);
  await reopenSavedOffice(transitions,paper(1).replace(':not([hidden])',''));
  assert.deepEqual(await native(),applied);
  const reader = '.document-reading-controls:not([hidden]) ';
  await wait(reader + '.slide-picker', 'show the native read-mode page picker');
  await valueOf(reader + '.slide-picker', '1');
  await mouseClick(reader + button('从当前页放映'));
  await wait(stage, 'start the actual saved presentation');
  await key('PageDown',34);
  const outgoing = stage + ' .office-slide-transition-layer[data-slide-transition-outgoing]';
  await wait(outgoing, 'paint the authored cover transition in the real audience window');
  await shot('pptx-ui-020-shared-transition-in-slideshow');
  await hit('close audience view',stage + ' ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(join(project,transitions),join(savedChecklistSamples,'pptx-ui-020-transitions-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-ui-020-transition-gallery-proof.json'),JSON.stringify({
      mixed:before, applied, transitionParts, scrolled, thumbnails:state.previews,
    },null,2)+'\n');
  }
  passed('PPTX-UI-020 scrollable transition gallery, mixed selection, real preview and one native change through playback');
}

export async function checkPptxLayoutStyleGalleryDesktop(context) {
  const { evaluate, hit, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until } = context;
  const { deck, history, open, status, tab, wait, painted } = pptxGuideDesktopDriver(context);
  const zip = () => unzipSync(readFileSync(join(project, layouts)));
  const native = async () => (await deck()).slides.map(page => page.layout?.partPath);
  const takeLayout = async () => (await native())[0];
  const same = (expected,label) => until(async () => await takeLayout() === expected,label);
  const reader = '.document-reading-controls:not([hidden]) ';
  await resize(1540, 660);
  const sourceLayouts = zip();
  await open(layouts);
  await tab('开始');
  const originalLayout = await takeLayout();
  const roster=(await deck()).slides.map(s=>s.id);
  const partPath = (await deck()).slides[0].partPath;
  const layoutLink = posix.join(posix.dirname(partPath), '_rels', posix.basename(partPath) + '.rels');
  const layoutRevision = await status();
  await evaluate(`(() => {
    const request = window.requestIdleCallback.bind(window);
    window.styleGalleryIdle = { request, queued: [] };
    window.requestIdleCallback = (callback, options) => -window.styleGalleryIdle.queued.push([callback,options]);
  })()`);
  const release = () => evaluate(`(() => {
    const {request, queued} = window.styleGalleryIdle;
    window.requestIdleCallback = request;
    delete window.styleGalleryIdle;
    for (const [callback,options] of queued) request(callback,options);
  })()`);
  const cardSizes = () => evaluate(`[...${ui(layoutPanel)}.querySelectorAll('[data-layout-part]:not([hidden])')].map(card => {
    const frame = card.querySelector('.office-slide-layout-preview');
    const { width,height } = frame.getBoundingClientRect();
    return { card:card.dataset.layoutPart, width,height, row:card.getBoundingClientRect().height };
  })`);
  let placeholders;
  try {
    await mouseClick(ribbon + button('版式'));
    await wait(layoutPanel + ' [data-slide-style-loading]', 'display reserved space while layout thumbnails are still queued');
    await evaluate(`Promise.all(${ui(layoutPanel)}.getAnimations().map(animation => animation.finished)).then(() => true)`);
    placeholders = await cardSizes();
    assert.ok(placeholders.length >= 9 && placeholders.every(card => card.width > 80 && card.height > 40));
    assert.equal(await evaluate(`${ui(layoutPanel + ' [aria-current=true]')}?.dataset.layoutPart`), originalLayout);
    assert.equal((await status()).revision, layoutRevision.revision);
    await shot('pptx-ui-020-fixed-size-layout-placeholders');
  } finally { await release() }
  await until(() => evaluate(`!${ui(layoutPanel + ' [data-slide-style-loading]')}`), 'paint the styled thumbnails without moving the gallery');
  assert.deepEqual(await cardSizes(),placeholders);
  await shot('pptx-ui-020-layouts-filled-without-reflow');
  const target = placeholders.find(card => card.card !== originalLayout).card;
  const selector = layoutPanel + ' [data-layout-part=' + JSON.stringify(target) + ']';
  await mouseClick(selector);
  await same(target,'apply the selected native layout');
  await history('撤销');
  await same(originalLayout,'restore the original authored layout');
  await painted();
  assert.deepEqual((await deck()).slides.map(s=>s.id),roster);
  await tab('设计');
  await mouseClick(ribbon + button('版式'));
  await wait(selector,'reuse the same layout from Design');
  await evaluate(`Promise.all(${ui(layoutPanel)}.getAnimations().map(animation => animation.finished)).then(() => true)`);
  assert.deepEqual((await cardSizes()).map(c=>c.card),placeholders.map(c=>c.card));
  await mouseClick(selector);
  await same(target,'apply from Design without adding a slide');
  await painted();
  assert.deepEqual((await deck()).slides.map(s=>s.id),roster);
  await history('撤销');
  await same(originalLayout,'undo Design layout');
  await painted();
  await history('重做');
  await same(target,'restore the exact selected native layout');
  await saveDocument();
  const written = zip();
  const layoutParts = Object.keys(sourceLayouts).filter(part => !written[part] || !Buffer.from(sourceLayouts[part]).equals(written[part])).sort();
  assert.ok(layoutParts.includes(layoutLink),JSON.stringify({ layoutLink, layoutParts }));
  assert.equal(layoutParts.some(part => part.includes('slideMaster') || part.includes('slideLayout')),false);
  await reopenSavedOffice(layouts,paper(1).replace(':not([hidden])',''));
  assert.equal(await takeLayout(),target);
  assert.deepEqual((await deck()).slides.map(s=>s.id),roster);
  await mouseClick(reader + button('从当前页放映'));
  await wait(stage + ' .slide-surface', 'paint the saved layout in the actual audience view');
  await shot('pptx-ui-020-selected-layout-in-slideshow');
  await hit('close the saved layout presentation',stage + ' ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(join(project,layouts),join(savedChecklistSamples,'pptx-ui-020-layout-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-ui-020-gallery-proof.json'),JSON.stringify({
      placeholders, originalLayout, target, layoutParts,
    },null,2)+'\n');
  }
  passed('PPTX-UI-020 fixed-size asynchronous placeholders, selected layout, undo redo and actual presentation');
}
