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
export const pptxTouchFixtures = [fixture];
const viewport = '.office-center .document-body';
const paper = viewport + ' .slide-surface[data-document-page="1"]:not([hidden])';
const drawing = paper + ' [data-slide-text-object="slide:4"]';
const handle = drawing + ' .office-slide-resize-handle[data-direction="se"]';
const gallery = '.menu[role=menu]';
const zoom = '.slide-status-tools input[data-zoom]';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const show = '.office-slideshow[open]';

export async function checkPptxTouchDesktop(context) {
  const { call, evaluate, hit, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, ui, until, valueOf } = context;
  const { box, deck, drawing: model, history, hitShape, mouse, nextFrame, open, painted, status, tab, wait } = pptxGuideDesktopDriver(context);
  const sourceFile = join(project, fixture), source = unzipSync(readFileSync(sourceFile));
  await resize(1540,950);
  await open(fixture);
  const original = (await model('4')).bounds;
  const layout = (await deck()).slides[0].layout.partPath;
  const target = await hitShape('4');
  await mouse('mousePressed', target);
  await mouse('mouseReleased', target);
  await wait(handle, 'show the actual mouse resize control');
  const mouseSize = (await box(handle)).width;
  const before = await status();
  const event = (type, ...points) => call('Input.dispatchTouchEvent', {
    type, touchPoints: points.map(({ x,y }, id) => ({ id, x,y, radiusX:4, radiusY:4, force:.65 })),
  });
  const press = point => event('touchStart',point);
  const move = point => event('touchMove',point);
  const end = () => event('touchEnd');
  const key = async (key, code) => {
    for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent', { type,key,code:key,windowsVirtualKeyCode:code });
  };
  await call('Emulation.setTouchEmulationEnabled', { enabled:true, maxTouchPoints:2 });
  try {
    await press(target);
    const menu = gallery + ' [role=menuitem][aria-label="剪切"]';
    await wait(menu, 'route an actual touchscreen event long press to the native object context menu');
    await end();
    assert.equal((await status()).revision,before.revision);
    assert.equal(await evaluate(`${ui(drawing)}.classList.contains('office-active-object')`),true);
    assert.equal(await evaluate(`Boolean(${ui(paper + '[data-slide-touch]')})`),true);
    await shot('pptx-ui-034-touch-context-menu-and-handles');
    await key('Escape',27);
    await until(() => evaluate(`!${ui(menu)}`), 'close the long-press context menu before dragging');
    const grip = await box(handle);
    assert.ok(grip.width >= 24 && grip.width > mouseSize);
    const start = { x:grip.left + grip.width / 2 + 5, y:grip.top + grip.height / 2 + 5 };
    const finish = {x:start.x + 31,y:start.y + 25};
    await press(start);
    await move(finish);
    await wait('.office-slide-gesture-readout', 'start dragging the touch resize handle slightly outside its marker');
    assert.equal((await status()).revision,before.revision);
    await shot('pptx-ui-034-touch-resize-draft');
    await end();
    await until(async () => (await status()).cursor === before.cursor + 1, 'commit one native resize from the touch grip');
    await painted();
    const changed = (await model('4')).bounds;
    assert.ok(changed.width > original.width && changed.height > original.height);
    await history('撤销');
    await painted();
    assert.deepEqual((await model('4')).bounds,original);
    await history('重做');
    await painted();
    assert.deepEqual((await model('4')).bounds,changed);
    const baseline = await status();
    const inside = await box(paper);
    const center = { x:inside.left + inside.width * .57, y:inside.top + inside.height * .74 };
    const span = x => [{x:center.x - x,y:center.y},{x:center.x + x,y:center.y}];
    const oldZoom = await evaluate(`parseFloat(${ui(zoom)}.value)`);
    await event('touchStart',...span(45));
    await event('touchMove',...span(72));
    await event('touchEnd');
    const increased = await until(() => evaluate(`(() => {
      const zoom = parseFloat(${ui(zoom)}.value);
      return zoom > ${oldZoom} * 1.4 ? zoom : 0;
    })()`), 'pinch zoom updates the displayed PPTX scale around its touch midpoint');
    const afterPinch = await box(paper);
    assert.ok(Math.abs((center.x - inside.left) / inside.width - (center.x - afterPinch.left) / afterPinch.width) < .018);
    assert.equal((await status()).revision,baseline.revision);
    assert.deepEqual((await model('4')).bounds,changed);
    await shot('pptx-ui-034-two-finger-pinch-scroll-anchor');

    await valueOf(zoom,'200');
    await nextFrame();
    await tab('审阅');
    await mouseClick('.document-ribbon:not([hidden]) ' + button('画笔'));
    const scrollTop = () => evaluate(`${ui(viewport)}.scrollTop`);
    const view = await box(viewport);
    const sheet = await box(paper);
    const x = Math.max(view.left, sheet.left) + Math.min(view.width, sheet.width) * .65;
    const y = Math.max(view.top, sheet.top) + Math.min(view.height, sheet.height) * .6;
    const scrollFrom = await scrollTop();
    await press({x,y});
    for (const delta of [18,42,80,120]) {
      await move({x,y:y - delta});
      await nextFrame();
    }
    await end();
    const scrollTo = await until(async () => (await scrollTop()) > scrollFrom + 25 && await scrollTop(),
      'single-finger panning remains available beside the pressure pen tool');
    assert.equal(await evaluate(`Boolean(${ui(paper + ' [data-live-ink]')})`),false);
    assert.equal((await status()).revision,baseline.revision);
    await key('Escape',27);
    const mouseReset = { x:view.left + view.width * .5, y:view.top + view.height * .4 };
    await call('Emulation.setTouchEmulationEnabled', { enabled:false });
    await mouse('mousePressed', mouseReset);
    await mouse('mouseReleased', mouseReset);
    assert.equal(await evaluate(`Boolean(${ui(paper + '[data-slide-touch]')})`),false);
    await saveDocument();
    const saved = unzipSync(readFileSync(sourceFile));
    assert.deepEqual(Object.keys(source).filter(part => !Buffer.from(source[part]).equals(saved[part])),['ppt/slides/slide1.xml']);
    await reopenSavedOffice(fixture,paper);
    assert.equal((await deck()).slides[0].layout.partPath,layout);
    assert.deepEqual((await model('4')).bounds,changed);
    await mouseClick('.document-reading-controls:not([hidden]) ' + button('从当前页放映'));
    await wait(show + ' [data-presentation-shape="4"]','play the native resized object after a cold reopen');
    await hit('close the native presentation',show + ' ' + button('关闭'));
    if (savedChecklistSamples) {
      copyFileSync(sourceFile,join(savedChecklistSamples,'pptx-ui-034-touch-resize-reopened.pptx'));
      writeFileSync(join(savedChecklistSamples,'pptx-ui-034-touch-proof.json'),JSON.stringify({
        input: 'Chromium CDP touchscreen on the desktop app', mouseSize, touchSize:grip.width, oldZoom, increased, scrollFrom, scrollTo,
        original, changed, layout,
      },null,2)+'\n');
    }
  } finally { await call('Emulation.setTouchEmulationEnabled', { enabled:false }) }
  passed('PPTX-UI-034 desktop synthetic touchscreen long press, larger resize hit target, dual touch zoom, and touch scroll beside pen');
}
