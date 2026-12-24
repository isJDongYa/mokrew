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
import { chmodSync, copyFileSync, mkdirSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const name = 'pptx-17-master-layout-design.pptx';
export const pptxStatusFixtures = [name];
const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const shape = id => page(1) + ' [data-slide-shape=' + JSON.stringify(id) + ']';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const activity = '.editor-status .slide-activity-status:not([hidden])';
const summary = '.editor-status .slide-summary-status:not([hidden])';
const dirty = '.editor-status .slide-dirty-status:not([hidden])';
const fonts = '.editor-status .office-font-warning:not([hidden])';
const save = '.office-quick-actions button[aria-label="保存"]:not(:disabled)';

export async function checkPptxStatusDesktop(context) {
  const { call, evaluate, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice, resize,
    savedChecklistSamples, shot, ui, until, valueOf } = context;
  const g = pptxGuideDesktopDriver(context);
  const path = join(project, name);
  const before = readFileSync(path);
  const line = selector => evaluate(ui(selector) + '?.textContent');
  const textIs = (selector, text) => until(async () => await line(selector) === text, 'display ' + text);
  const absent = selector => until(() => evaluate('!' + ui(selector)), 'retire ' + selector);
  const select = async (id, modifiers = 0) => {
    const at = await g.hitShape(id);
    await g.mouse('mousePressed', at, modifiers);
    await g.mouse('mouseReleased', at, modifiers);
    return at;
  };
  const pose = async () => {
    const { revision, cursor, dirty } = await g.status();
    return { revision, cursor, dirty };
  };
  const moved = async point => call('Input.dispatchMouseEvent', { type:'mouseMoved', ...point });
  const footerPaint = selector => evaluate('(() => { const node = ' + ui(selector)
    + '; const css = getComputedStyle(node); return {background:css.backgroundColor,cursor:css.cursor}; })()');
  const zoom = '.slide-status-tools button[aria-label="适应整页"]';

  await resize(1580,960);
  await openOffice(name,page(1));
  const deck = await g.deck();
  const total = deck.slides.length;
  await textIs(summary,'1 / ' + total + ' · 只读');
  const readPicker = '.document-reading-controls:not([hidden]) select.slide-picker';
  await valueOf(readPicker,'2');
  await textIs(summary,'2 / ' + total + ' · 只读');
  await valueOf(readPicker,'1');
  await textIs(summary,'1 / ' + total + ' · 只读');
  await g.edit();
  await textIs(summary,'编辑');
  await mouseClick(zoom);
  await g.nextFrame();
  await applyLiveWorkbenchTheme(context, 'dark');
  const members = deck.slides[0].elements.filter(item => item.type === 'shape' && item.bounds?.width > 300000).slice(0,2);
  const [first,second] = members.map(item => item.id);
  assert.ok(first && second);
  const native = async () => (await g.deck()).slides[0].elements.find(item => item.id === first).bounds;
  await select(first);
  await textIs(summary,'选中 1 个对象');
  await select(second,8);
  await textIs(summary,'选中 2 个对象');
  await mouseClick('.office-nav [data-slide-number="2"]');
  await textIs(summary,'编辑');
  await mouseClick('.office-nav [data-slide-number="1"]');
  await textIs(summary,'选中 2 个对象');
  await g.wait(fonts, 'show the installed-font check in the presentation status bar');
  const plain = await footerPaint(summary);
  const idleFont = await footerPaint(fonts);
  await moved(await mousePoint(summary));
  await g.nextFrame();
  assert.deepEqual(await footerPaint(summary),plain);
  assert.equal(plain.cursor,'default');
  await moved(await mousePoint(fonts));
  await g.nextFrame();
  await evaluate('Promise.all(' + ui(fonts) + '.getAnimations().map(animation => animation.finished.catch(() => {}))).then(() => {})');
  const hovered = await footerPaint(fonts);
  assert.notEqual(hovered.background,idleFont.background);
  assert.equal(hovered.cursor,'pointer');
  await mouseClick(fonts);
  await g.wait('.menu [role=menuitem][disabled]', 'open the details only from the clickable status item');
  await g.cancel();

  await select(first);
  await textIs(summary,'选中 1 个对象');
  const initial = await pose();
  const initialBounds = await native();
  for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent', {
    type, key:'ArrowRight', code:'ArrowRight', windowsVirtualKeyCode:39,
  });
  await textIs(dirty,'未保存');
  const expected = { ...initialBounds, x:initialBounds.x+12700 };
  await until(async () => (await native()).x === expected.x, 'commit the one-point geometry edit');
  await g.history('撤销');
  await absent(dirty);
  assert.deepEqual(await native(),initialBounds);
  await g.history('重做');
  await textIs(dirty,'未保存');
  assert.deepEqual(await native(),expected);
  assert.equal((await pose()).cursor,initial.cursor+1);

  const permission = statSync(project).mode & 0o777;
  let saveError;
  try {
    chmodSync(project,permission & ~0o222);
    await mouseClick(save);
    saveError = await until(async () => {
      const message = await line(activity + '[data-slide-task-error]');
      return message?.startsWith('保存失败') && message;
    },'show the real write error in the nonblocking presentation footer');
    assert.deepEqual(readFileSync(path),before);
    assert.equal((await pose()).dirty,true);
    assert.equal(await evaluate('Boolean(document.querySelector("dialog[open]"))'),false);
    await select(second);
    await textIs(summary,'选中 1 个对象');
    assert.equal(await line(activity),saveError);
    await shot('pptx-ui-032-disk-write-error-dark');
  } finally { chmodSync(project,permission) }

  const id = await context.activeDocument();
  await applyLiveWorkbenchTheme(context, 'light');
  await evaluate(`(() => {
    const fetcher = window.fetch;
    const probe = window.pptxStatusSave = {calls:0, restore:() => { window.fetch = fetcher }};
    window.fetch = async (url, init) => {
      const payload = url === '/api/action' && init?.body && JSON.parse(init.body);
      if (payload?.action === 'document.save' && payload.args.id === ${JSON.stringify(id)}) {
        probe.calls++;
        await new Promise(resolve => { probe.release = resolve });
      }
      return fetcher(url,init);
    };
  })()`);
  try {
    await mouseClick(save);
    await textIs(activity,'保存中…');
    await until(() => evaluate('Boolean(window.pptxStatusSave.release)'), 'hold the actual native save request while inspecting its visible progress');
    await mouseClick(save);
    assert.equal(await evaluate('window.pptxStatusSave.calls'),1);
    assert.deepEqual(readFileSync(path), before);
    await select(first);
    assert.equal(await line(activity),'保存中…');
    await shot('pptx-ui-032-saving-light');
    await evaluate('window.pptxStatusSave.release()');
    await until(async () => !(await pose()).dirty, 'save the authoring edit to the real PPTX file');
    await absent(activity);
    await absent(dirty);
  } finally {
    await evaluate('window.pptxStatusSave.release?.(); window.pptxStatusSave.restore()');
  }

  const originalZip = unzipSync(before);
  const savedZip = unzipSync(readFileSync(path));
  const changed = Object.keys(originalZip).filter(part => !savedZip[part] || !Buffer.from(savedZip[part]).equals(originalZip[part]));
  assert.deepEqual(changed,[deck.slides[0].partPath]);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'pptx-ui-032-reopened.pptx'));
  await reopenSavedOffice(name,page(1));
  await textIs(summary,'1 / ' + total + ' · 只读');
  assert.deepEqual(await native(),expected);
  await g.edit();
  await g.present();
  const presented = stage + ' [data-presentation-shape=' + JSON.stringify(first) + ']';
  await g.wait(presented,'verify the restored PPTX object on the actual stage');
  await shot('pptx-ui-032-saved-position-in-show');
  await g.cancel();
  await absent(stage);

  await g.tab('工具');
  const output = savedChecklistSamples ?? join(project,'status-output');
  mkdirSync(output,{recursive:true});
  const { width,height } = deck.slideSize;
  const pixelWidth = Math.round(width/9525), pixelHeight = Math.round(height/9525);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:output});
  await evaluate(`(() => {
    const toBlob = HTMLCanvasElement.prototype.toBlob;
    const probe = window.pptxStatusImage = {restore:() => {HTMLCanvasElement.prototype.toBlob=toBlob}};
    HTMLCanvasElement.prototype.toBlob = function(callback,...options) {
      if (this.width !== ${pixelWidth} || this.height !== ${pixelHeight}) return toBlob.call(this,callback,...options);
      return toBlob.call(this,blob => { probe.release = () => callback(blob); },...options);
    };
  })()`);
  let file;
  const exportState = await pose();
  try {
    await g.tool('导出当前幻灯片图像');
    await textIs(activity,'正在生成幻灯片图片…');
    await until(() => evaluate('Boolean(window.pptxStatusImage.release)'), 'render the real PNG while retaining the progress display');
    await select(second);
    await textIs(summary,'选中 1 个对象');
    assert.equal(await line(activity),'正在生成幻灯片图片…');
    await shot('pptx-ui-032-rendering-image');
    await evaluate('window.pptxStatusImage.release()');
    file = await until(() => readdirSync(output).find(file => file.endsWith('.png')), 'download the real slide raster');
    await absent(activity);
  } finally {
    await evaluate('window.pptxStatusImage.release?.(); window.pptxStatusImage.restore()');
    await call('Page.setDownloadBehavior',{behavior:'default'});
  }
  const image = await loadImage(readFileSync(join(output,file)));
  assert.deepEqual([image.width,image.height],[pixelWidth,pixelHeight]);
  assert.deepEqual(await pose(),exportState);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-ui-032-status-proof.json'),JSON.stringify({
    total,selected:[first,second],plain,hovered,saveError,changed,initialBounds,expected,image:{file,width:image.width,height:image.height},
  },null,2)+'\n');
  passed('PPTX-UI-032 page and selection status, clickable font detail, real write failure, saving, rendering and cold playback');
}
