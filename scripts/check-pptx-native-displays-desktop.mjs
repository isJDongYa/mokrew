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
import { execFileSync, spawn } from 'node:child_process';
import { once } from 'node:events';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { capturePptxAudience, pptxPresenterFixtures } from './check-pptx-presenter-desktop.mjs';
export const pptxNativeDisplayFixtures = pptxPresenterFixtures;

const [fixture] = pptxPresenterFixtures;
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const object = paper + ' [data-slide-shape="3"]';
const sizeHandle = object + ' .office-slide-resize-handle[data-direction="se"]';
const zoom = '.editor-toolbar .slide-status-tools input[data-zoom]';
const dialog = '.office-slideshow[open]';
const stage = '.office-slideshow-stage';
const companion = '.office-slide-companion[open]';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const ribbon = '.document-ribbon:not([hidden]) ';
const clock = dialog + ' .office-presenter-timer';
const launch = ribbon + button('演讲者视图');

export async function startDisplay(helper,mode='1x') {
  const process = spawn(helper, [mode], { stdio:['pipe','pipe','inherit'] });
  const rows = createInterface({ input: process.stdout });
  const exit = once(process,'exit');
  const close = async () => {
    process.stdin.end();
    if (process.exitCode === null && process.signalCode === null) await exit;
    rows.close();
  };
  try {
    const [line] = await Promise.race([once(rows,'line',{signal:AbortSignal.timeout(8000)}),
      exit.then(([code]) => { throw new Error('WindowServer test display exited with code ' + code) })]);
    return { state: JSON.parse(line), close };
  } catch (error) { await close(); throw error }
}

async function withAudience(http, use) {
  const target = (await fetch(http + '/json/list', { signal: AbortSignal.timeout(3000) }).then(response => response.json()))
    .find(page => page.type === 'page' && page.title === 'mokrew 放映');
  assert.ok(target, 'connect to the independent audience window on its own display');
  const socket = new WebSocket(target.webSocketDebuggerUrl);
  try {
    await once(socket,'open',{ signal:AbortSignal.timeout(6000) });
    let id = 0;
    await use(async (method, params = {}) => {
      const reply = once(socket,'message',{ signal:AbortSignal.timeout(5000) });
      socket.send(JSON.stringify({ id:++id, method, params }));
      const [raw] = await reply;
      const result = JSON.parse(raw.data);
      if (result.error) throw new Error(result.error.message);
      return result.result;
    });
  } finally { socket.close() }
}

async function centerColor(capture) {
  const picture = await loadImage(capture.pixels);
  const canvas = createCanvas(picture.width, picture.height);
  const paint = canvas.getContext('2d');
  paint.drawImage(picture,0,0);
  return [...paint.getImageData(Math.floor(canvas.width / 2),Math.floor(canvas.height / 2),1,1).data];
}

export const checkPptxNativeDisplaysDesktop = context => checkNativeDisplays(context, false);
export const checkPptxNativeAudienceDesktop = context => checkNativeDisplays(context, true);

async function checkNativeDisplays(context, checkPresenter) {
  const { call, debugHttp, desktopPid, evaluate, hit, mouseClick, passed, project, savedChecklistSamples,
    shot, ui, until, valueOf } = context;
  const { box, deck, hitShape, mouse, nextFrame, open, status, tab, wait } = pptxGuideDesktopDriver(context);
  const helper = process.env.MOKREW_PPTX_TEST_DISPLAY;
  const windowTool = process.env.MOKREW_PPTX_TEST_NATIVE_WINDOW;
  assert.equal(process.platform, 'darwin', 'The native display scenarios require macOS');
  assert.ok(helper, 'Set MOKREW_PPTX_TEST_DISPLAY to the compiled scripts/check-pptx-native-display-macos.m');
  const initialSystem = JSON.parse(execFileSync(helper,['state'],{encoding:'utf8'}));
  assert.equal(initialSystem.screens.length,1);
  const owner = initialSystem.screens[0];
  const source = readFileSync(join(project,fixture));
  const virtual = await startDisplay(helper);
  try {
    const second = virtual.state.screens.find(screen => screen.id === virtual.state.display);
    assert.ok(second && second.scale !== owner.scale && second.id !== owner.id);
    const desktop = () => evaluate('window.mokrew.presentationDisplays()');
    await until(async () => (await desktop()).some(display => display.id === second.id), 'receive the new real WindowServer display through Electron');
    const geometry = () => evaluate(`({ x:window.screenX,y:window.screenY,width:outerWidth,height:outerHeight,
      cssWidth:innerWidth,dpr:devicePixelRatio,paper:${ui(paper)}?.getBoundingClientRect().toJSON() })`);
    let nativeHandle;
    try { nativeHandle = (await call('Browser.getWindowForTarget', {})).windowId } catch { /* Electron may omit the browser manager. */ }
    let usedBounds = false;
    const place = async (screen, offset, width, height) => {
      const left = screen.x + offset, top = screen.y + 50;
      let moved = false;
      if (nativeHandle !== undefined) {
        try {
          await call('Browser.setWindowBounds', { windowId:nativeHandle,bounds:{left,top,width,height,windowState:'normal'} });
          moved = true;
          usedBounds = true;
        } catch { /* Use the OS window geometry API for this Electron build. */ }
      }
      if (!moved) {
        assert.ok(windowTool, 'Set MOKREW_PPTX_TEST_NATIVE_WINDOW to the compiled scripts/check-pptx-native-window-macos.swift');
        execFileSync(windowTool,[desktopPid,left,top,width,height].map(String));
      }
      await until(async () => {
        const result = await geometry();
        return Math.abs(result.width - width) <= 3 && Math.abs(left - result.x) <= 3
          && result.dpr === screen.scale && result;
      }, 'move and resize the actual workbench window on ' + screen.name);
      await nextFrame();
      return geometry();
    };
    await place(owner,100,1380,880);
    await open(fixture);
    const native = await deck(), prior = await status();
    if (!checkPresenter) {
      const ordinary = await hitShape('3');
      await mouse('mousePressed',ordinary);
      await mouse('mouseReleased',ordinary);
      await wait(sizeHandle,'show the original native object handles');
      await call('Page.bringToFront');
      await evaluate(`${ui(object)}.focus({ preventScroll: true })`);
      const handle = async () => {
        const shape = await box(object), point = await box(sizeHandle);
        assert.ok(Math.abs(shape.right - point.left - point.width / 2) < 1 && Math.abs(shape.bottom - point.top - point.height / 2) < 1);
        return { css:point.width, pixels:point.width * (await geometry()).dpr };
      };
      const focus = () => evaluate(`document.activeElement === ${ui(object)}`);
      assert.equal(await focus(),true);
      const before = { frame:await geometry(), handle:await handle() };
      await shot('pptx-ui-031-primary-native-scale');
      const resized = await place(owner,125,1120,760);
      assert.ok(resized.paper.width < before.frame.paper.width);
      assert.equal(await focus(),true);
      const moved = { frame:await place(second,85,1100,790), handle:await handle() };
      assert.equal(await focus(),true);
      assert.ok(Math.abs(before.handle.css - moved.handle.css) < 1.1);
      assert.ok(before.handle.pixels > moved.handle.pixels * 1.8);
      await shot('pptx-ui-031-real-secondary-native-scale');
      let maximized = false;
      if (usedBounds && nativeHandle !== undefined) {
        try {
          await call('Browser.setWindowBounds',{windowId:nativeHandle,bounds:{windowState:'maximized'}});
          maximized = true;
        } catch { /* Fall back to expanding the actual AppKit window bounds. */ }
      }
      if (!maximized) await place(second,4,second.width - 8,second.height - 54);
      const large = await until(async () => {
        const current = await geometry();
        return current.width >= moved.frame.width + 100 && current.dpr === second.scale && current;
      },'maximize the actual workbench on the secondary screen');
      const wide = { frame:large, handle:await handle() };
      await place(second,85,1100,790);
      await wait(sizeHandle,'recalculate the restored dock controls');
      const restored = { frame:await geometry(), handle:await handle() };
      assert.equal(await evaluate(`${ui(object)}.classList.contains('office-active-object')`),true);
      await place(owner,110,1380,870);
      await valueOf(zoom,'97');
      await tab('视图');
      await hit('open the independent presentation viewport',ribbon + button('打开第二视图'));
      await wait(companion,'show the independent presentation pane');
      const otherZoom = companion + ' input[data-zoom]';
      await valueOf(otherZoom,'75');
      await mouseClick(companion + ' ' + button('下一页'));
      await until(() => evaluate(`${ui(companion)}.dataset.slideCompanionPage === '2'`),'navigate the second viewport independently');
      assert.equal(await evaluate(`${ui(zoom)}.value`),'97%');
      assert.equal(await evaluate(`${ui(otherZoom)}.value`),'75%');
      assert.equal(await evaluate(`Boolean(${ui(companion + ' .office-slide-resize-handle')})`),false);
      await hit('close the independent presentation viewport',companion + ' ' + button('关闭'));
      assert.equal(await evaluate(`${ui(object)}.classList.contains('office-active-object')`),true);
      assert.equal((await status()).revision,prior.revision);
      await virtual.close();
      await until(async () => !(await desktop()).some(display => display.id === second.id),'remove the temporary WindowServer display');
      const finalSystem = JSON.parse(execFileSync(helper,['state'],{encoding:'utf8'}));
      assert.deepEqual(finalSystem.screens,initialSystem.screens);
      if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-ui-031-native-display-proof.json'),JSON.stringify({
        initialSystem, configured:virtual.state, finalSystem, resize:{ before,resized,moved,wide,restored,usedBounds,maximized },
        editorZoom:'97%', otherZoom:'75%', unchangedRevision:prior.revision,
      },null,2)+'\n');
      passed('PPTX-UI-031 native workbench window movement across WindowServer backing scales and independent viewports');
      return;
    }

    await valueOf(zoom,'97');
    await tab('放映');
    await evaluate(`(() => {
      const open = window.open.bind(window);
      window.open = (...args) => {
        const child = open(...args);
        if (args[1]?.startsWith('mokrew-presentation-')) window.displayTestAudience = child;
        return child;
      };
    })()`);
    await mouseClick(launch);
    const picker = '.form-popover select[aria-label="放映屏幕"]';
    await wait(picker,'show the accessible audience chooser with both WindowServer monitors');
    await valueOf(picker,String(second.id));
    await mouseClick('.form-popover button[type=submit]');
    const audience = () => evaluate(`(() => {
      const view = window.displayTestAudience;
      if (!view || view.closed) return;
      const stage = view.document.querySelector(${JSON.stringify(stage)});
      return { id:stage?.dataset.slideId, x:view.screenX, y:view.screenY, scale:view.devicePixelRatio,
        width:view.outerWidth,height:view.outerHeight, blank:stage?.dataset.blank,
        private: Boolean(view.document.querySelector('.office-presenter-notes, .office-slideshow-controls, .office-slide-resize-handles')),
        text:view.document.body.innerText };
    })()`);
    const first = native.slides.find(slide => !slide.hidden);
    const next = native.slides.filter(slide => !slide.hidden)[1];
    const firstAudience = await until(async () => {
      const value = await audience();
      return value?.id === first.id && value.width > 0 && value.height > 0 && value;
    },'paint the actual audience window on the new macOS display');
    assert.deepEqual([firstAudience.x,firstAudience.y,firstAudience.width,firstAudience.height,firstAudience.scale],
      [second.x,second.y,second.width,second.height,second.scale]);
    assert.equal(firstAudience.private,false);
    assert.ok(first.notes.text);
    assert.ok(!firstAudience.text.includes(first.notes.text));
    assert.equal(await evaluate(`${ui(dialog + ' .office-presenter-notes p')}.textContent`), first.notes.text);
    await until(() => evaluate(`${ui(clock)}.dateTime !== 'PT0S'`),'run the private presenter clock');
    const actualAudienceImage = await capturePptxAudience(context);
    await shot('pptx-117-presenter-with-private-notes');
    for (const [label,color,value] of [['黑屏','black',0],['白屏','white',255]]) {
      await mouseClick(dialog + ' ' + button(label));
      await until(async () => (await audience())?.blank === color,'synchronize both windows in ' + color + ' mode');
      const cover = await evaluate(`(async () => {
        const view = window.displayTestAudience;
        await new Promise(done => view.requestAnimationFrame(() => view.requestAnimationFrame(() => done())));
        const stage = view.document.querySelector(${JSON.stringify(stage)});
        const style = view.getComputedStyle(stage, '::after');
        return {
          formats: [...view.document.head.querySelectorAll('style[data-document-ui]')].map(s => s.dataset.documentUi),
          mode: stage.dataset.blank, color: style.backgroundColor,
          full: stage.clientWidth === view.innerWidth && stage.clientHeight === view.innerHeight,
        };
      })()`);
      const image = await capturePptxAudience(context);
      if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-117-audience-' + color + '.png'),image.pixels);
      assert.equal(image.targetId,actualAudienceImage.targetId);
      assert.deepEqual(cover,{ formats:['pptx'], mode:color, color:`rgb(${value}, ${value}, ${value})`, full:true });
      assert.deepEqual(await centerColor(image),[value,value,value,255]);
      await mouseClick(dialog + ' ' + button(label));
      await until(async () => (await audience())?.blank === '','return from the same cover');
    }
    await mouseClick(dialog + ' ' + button('放映墨迹笔'));
    await withAudience(debugHttp, async send => {
      const expr = `document.querySelector('${stage} .slide-surface').getBoundingClientRect().toJSON()`;
      const canvas = (await send('Runtime.evaluate',{ expression:expr,returnByValue:true })).result.value;
      const points = [[.17,.66],[.28,.71],[.41,.63]].map(([x,y]) => ({x:canvas.x + canvas.width * x,y:canvas.y + canvas.height * y}));
      for (const [index,p] of points.entries()) await send('Input.dispatchMouseEvent',{
        type:index ? 'mouseMoved' : 'mousePressed', ...p,button:'left',buttons:1,clickCount:1,
      });
      await send('Input.dispatchMouseEvent',{type:'mouseReleased', ...points.at(-1),button:'left',clickCount:1});
    });
    const shownInk = stage + ' .office-slide-ink-layer polyline:not([data-live-ink])';
    await until(() => evaluate(`Boolean(window.displayTestAudience?.document.querySelector(${JSON.stringify(shownInk)}))`),
      'draw a temporary annotation directly in the independent audience window');
    const previewWithInk = await capturePptxAudience(context);
    await mouseClick(dialog + ' ' + button('下一页'));
    await until(async () => (await audience())?.id === next.id,'advance both projected and private previews together');
    assert.equal((await audience()).private,false);
    assert.equal((await status()).revision,prior.revision);
    await virtual.close();
    await until(async () => !(await desktop()).some(display => display.id === second.id),'deliver the native WindowServer disconnect event');
    const discard = dialog + ' ' + button('放弃墨迹');
    await until(() => evaluate('window.displayTestAudience?.closed && !!' + ui(discard)),
      'disconnect closes the audience and asks the editor whether to keep temporary ink');
    assert.equal((await status()).revision,prior.revision);
    await shot('pptx-117-disconnect-ink');
    await hit('discard the temporary audience stroke', discard);
    await until(() => evaluate(`!${ui(dialog)} && window.displayTestAudience?.closed && document.activeElement === ${ui(launch)}`),
      'disconnect closes both windows, releases playback, and restores the source focus');
    assert.equal(await evaluate(`${ui(zoom)}.value`),'97%');
    assert.equal((await status()).revision,prior.revision);
    assert.deepEqual(readFileSync(join(project,fixture)),source);
    const finalSystem = JSON.parse(execFileSync(helper,['state'],{encoding:'utf8'}));
    assert.deepEqual(finalSystem.screens,initialSystem.screens);
    if (savedChecklistSamples) {
      writeFileSync(join(savedChecklistSamples,'pptx-117-actual-audience.png'),actualAudienceImage.pixels);
      writeFileSync(join(savedChecklistSamples,'pptx-117-deliberate-audience-ink.png'),previewWithInk.pixels);
      writeFileSync(join(savedChecklistSamples,'pptx-native-display-proof.json'),JSON.stringify({
        initialSystem, configured:virtual.state, finalSystem, firstAudience, nextPage:next.id, editorZoom:'97%', unchangedRevision:prior.revision,
      },null,2)+'\n');
    }
    passed('PPTX-117 native audience screen, annotations and covers, synchronized pages, and WindowServer removal teardown');
  } finally { await virtual.close() }
}
