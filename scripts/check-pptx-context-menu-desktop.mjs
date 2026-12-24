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
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const geometry = 'pptx-18-canvas-geometry-and-groups.pptx';
const pictures = 'pptx-23-picture-editing-and-shared-assets.pptx';
export const pptxContextMenuFixtures = [geometry,pictures];
const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const shape = (number,id) => page(number) + ' [data-slide-shape=' + JSON.stringify(id) + ']';
const menu = '#overlays .menu[role=menu]';
const item = label => menu + ' [role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const row = number => '.office-nav button[data-slide-number="' + number + '"]';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';

export async function checkPptxContextMenuDesktop(context) {
  const { call, evaluate, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until, valueOf } = context;
  const g = pptxGuideDesktopDriver(context);
  const mac = process.platform === 'darwin';
  const shortcut = mac ? '⌘' : 'Ctrl+';
  const pose = async () => {
    const { cursor, revision } = await g.status();
    return { cursor, revision };
  };
  const active = (number,ids) => until(() => evaluate(`JSON.stringify([...document.querySelectorAll(${JSON.stringify(page(number) + ' .office-active-object[data-slide-shape]')})]
    .map(node => node.dataset.slideShape).sort()) === ${JSON.stringify(JSON.stringify([...ids].sort()))}`), 'preserve the native selection ' + ids.join(','));
  const clear = () => until(() => evaluate('!' + ui(menu)), 'dismiss the native context menu');
  const dismiss = async () => { await g.cancel(); await clear() };
  const key = async (key, code, modifiers = 0) => {
    for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent', {
      type, key, code:key.length===1 ? 'Key'+key.toUpperCase() : key, windowsVirtualKeyCode:code, modifiers,
    });
  };
  async function clickAt(at, button = 'left', modifiers = 0) {
    const buttons = button === 'right' ? 2 : 1;
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...at, button, buttons, modifiers, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...at, button, buttons:0, modifiers, clickCount:1 });
  }
  const point = (number,id) => until(() => evaluate(`(() => {
    const node = ${ui(shape(number,id))}, box = node?.getBoundingClientRect();
    if (!box) return;
    for (const yFraction of [.26,.6,.81,.13]) for (const xFraction of [.32,.57,.73,.12,.9]) {
      const x = box.left + box.width*xFraction, y = box.top + box.height*yFraction;
      if (document.elementFromPoint(x,y)?.closest('[data-slide-shape]') === node) return {x,y};
    }
  })()`),'hit the real painted pixels for object ' + id);
  const choose = async number => {
    await mouseClick(row(number));
    await g.wait(page(number),'mount the desired slide for context hit testing');
    await g.nextFrame();
  };
  const open = async (at,label) => {
    await clickAt(at,'right');
    await g.wait(item(label),'open the target-specific context commands');
    await g.nextFrame();
    await evaluate('Promise.all(' + ui(menu) + '.getAnimations().map(animation => animation.finished.catch(() => {}))).then(() => {})');
  };
  const keyed = label => evaluate(ui(item(label) + ' kbd') + '?.textContent');

  await resize(1600,970);
  await g.open(geometry);
  await applyLiveWorkbenchTheme(context,'dark');
  const deck = await g.deck();
  const before = await pose();
  const groupPage = deck.slides[1];
  const group = groupPage.elements.find(item => item.type==='group');
  assert.ok(group);
  await choose(2);
  const hit = await point(2,group.children[0].id);
  await clickAt(hit);
  await active(2,[group.id]);
  await open(hit,'取消组合');
  await active(2,[group.id]);
  const initialMenu = await g.box(menu);
  assert.ok(Math.abs(initialMenu.left-hit.x)<=2);
  assert.ok(Math.abs(initialMenu.top-hit.y-4)<=2);
  assert.equal(await keyed('剪切'),shortcut+'X');
  assert.equal(await keyed('复制'),shortcut+'C');
  assert.equal(await keyed('粘贴'),shortcut+'V');
  assert.equal(await evaluate(ui(item('图层顺序')) + '.getAttribute("aria-haspopup")'),'menu');
  assert.equal(await evaluate(ui(item('图层顺序')) + '.querySelectorAll(".icon").length'),2);
  await shot('pptx-ui-021-group-selection-menu-dark');
  await evaluate(ui(item('图层顺序')) + '.focus()');
  await key('ArrowRight',39);
  const front = item('置于顶层'), back = item('置于底层');
  await g.wait(front,'open the layer submenu by its arrow key');
  await key('ArrowLeft',37);
  await until(() => evaluate('!' + ui(front) + ' && document.activeElement === ' + ui(item('图层顺序'))),
    'close only the submenu and return to its parent command');
  await dismiss();

  await choose(1);
  const [a,b,c] = ['Intake gate','Process check','Release bay'].map(name=>deck.slides[0].elements.find(item=>item.name===name).id);
  await clickAt(await point(1,a));
  await clickAt(await point(1,b),'left',8);
  await open(await point(1,b),'对齐对象');
  await active(1,[a,b]);
  assert.equal(await evaluate(ui(item('图层顺序') + ':disabled') + '?.querySelector("small")?.textContent'),'选择单个对象后可调整图层顺序');
  await dismiss();
  await open(await point(1,c),'编辑文字');
  await active(1,[c]);
  assert.equal(await keyed('编辑文字'),'F2');
  assert.equal(await evaluate(ui(item('编辑文字')) + '.previousElementSibling.getAttribute("role")'),'separator');
  await dismiss();

  await applyLiveWorkbenchTheme(context,'light');
  await resize(1080,460);
  await valueOf('.slide-status-tools input[data-zoom]','175%');
  const edge = await until(() => evaluate(`(() => {
    const paper = ${ui(page(1))};
    const body = ${ui('.document-body')}.getBoundingClientRect(), bounds = paper?.getBoundingClientRect();
    if (!bounds || bounds.width < 1500) return;
    for (let y=Math.min(body.bottom,bounds.bottom)-12; y>body.bottom-92; y-=8)
      for (let x=Math.min(body.right,bounds.right)-14; x>body.right-92; x-=8)
        if (document.elementFromPoint(x,y) === paper) return {x,y};
  })()`),'find bare slide paper close to the right and lower viewport edges');
  await open(edge,'设置背景格式');
  const flipped = await g.box(menu);
  const placement = await evaluate(`(() => {
    const element = ${ui(menu)};
    return { width: element.offsetWidth, client: element.clientWidth, scroll: element.scrollWidth,
      limit: parseFloat(element.style.maxWidth), left: element.offsetLeft, viewport: innerWidth };
  })()`);
  console.log('Narrow canvas menu', JSON.stringify({edge, flipped, placement}));
  assert.ok(placement.limit >= placement.width - 1, JSON.stringify(placement));
  assert.ok(flipped.right<=edge.x+2 && flipped.bottom<=edge.y-2,JSON.stringify({edge,flipped}));
  assert.ok(flipped.left>=5 && flipped.top>=5);
  assert.equal(await evaluate('Boolean(' + ui(item('删除对象')) + ')'),false);
  await active(1,[]);
  await shot('pptx-ui-021-menu-flipped-at-two-edges');
  const paperCommands=await evaluate('Array.from('+ui(menu)+'.querySelectorAll("[aria-label]"),n=>n.getAttribute("aria-label"))');
  for (const name of ['版式','重置占位符位置','设置背景格式','网格和参考线','标尺','新建批注']) assert.ok(paperCommands.includes(name),name);
  // The narrow standalone editor has less room above the pointer. Scroll the
  // menu as a user would if the last command extends beyond its visible edge.
  const addComment = item('新建批注');
  const commentBox = await g.box(addComment);
  if (commentBox.bottom > flipped.bottom) {
    await call('Input.dispatchMouseEvent', { type:'mouseWheel',
      x:Math.round(flipped.left + flipped.width/2), y:Math.round(flipped.top + flipped.height/2),
      deltaX:0, deltaY:Math.ceil(commentBox.bottom - flipped.bottom + 12) });
    await until(() => evaluate(`(() => {
      const list = ${ui(menu)}, item = ${ui(addComment)};
      if (!list?.scrollTop || !item) return false;
      const box = item.getBoundingClientRect();
      return box.bottom <= list.getBoundingClientRect().bottom &&
        item.contains(document.elementFromPoint(box.x + box.width/2, box.y + box.height/2));
    })()`), 'scroll the narrow menu to its last command');
    console.log('Visible menu after wheel', await evaluate(`${ui(menu)}.scrollTop`));
    await shot('pptx-ui-021-scroll-to-comment');
  }
  await mouseClick(addComment);
  await g.wait('.form-popover textarea','open slide comment from the bare paper');
  await mouseClick('.form-popover button[aria-label="取消"]');
  assert.deepEqual(await pose(),before);
  await open(edge,'网格和参考线');
  await mouseClick(item('网格和参考线'));
  await g.wait('.form-popover select','grid settings on bare paper');
  await g.cancel();
  assert.deepEqual(await pose(),before);
  passed('U-R20 blank paper context, no previous object, local comment and grid settings dismissed');

  await choose(1);
  await key('a',65,mac?4:2);
  await until(() => evaluate('document.querySelectorAll(".office-nav [data-slide-number][aria-pressed=true]").length === 2'),
    'select both authored pages before opening their thumbnail menu');
  await open(await mousePoint(row(1)),'删除幻灯片');
  const reason = '演示文稿至少保留一页';
  for (const label of ['剪切','删除幻灯片']) {
    const state = await evaluate(`(() => { const entry = ${ui(item(label))};
      return {disabled:entry.disabled,reason:entry.getAttribute('aria-description'),visual:entry.querySelector('small')?.textContent}; })()`);
    assert.deepEqual(state,{disabled:true,reason,visual:reason});
  }
  assert.equal(await evaluate('document.querySelectorAll(".office-nav [data-slide-number][aria-pressed=true]").length'),2);
  await shot('pptx-ui-021-disabled-thumbnail-reason');
  await dismiss();
  assert.deepEqual(await pose(),before);

  await resize(1600,970);
  await choose(2);
  await mouseClick('.slide-status-tools button[aria-label="适应整页"]');
  await g.nextFrame();
  const originalOrder = groupPage.elements.map(item=>item.id);
  const desired = originalOrder.filter(id=>id!==group.id);
  const toBack = originalOrder.indexOf(group.id)!==0;
  if (toBack) desired.unshift(group.id);
  else desired.push(group.id);
  const groupHit = await point(2,group.children[0].id);
  await open(groupHit,'图层顺序');
  await active(2,[group.id]);
  await mouseClick(item('图层顺序'));
  await g.wait(toBack?back:front,'show the native layer ordering command');
  await mouseClick(toBack?back:front);
  const liveOrder = async () => (await g.deck()).slides[1].elements.map(item=>item.id);
  const order = wanted => until(async () => JSON.stringify(await liveOrder())===JSON.stringify(wanted),'paint the native layering change');
  await order(desired);
  assert.equal((await pose()).cursor,before.cursor+1);
  await g.history('撤销');
  await order(originalOrder);
  await g.history('重做');
  await order(desired);
  const file = join(project,geometry);
  const startParts = unzipSync(readFileSync(file));
  await saveDocument();
  const parts = unzipSync(readFileSync(file));
  const changed = Object.keys(startParts).filter(path=>!parts[path] || !Buffer.from(parts[path]).equals(startParts[path]));
  assert.deepEqual(changed,[groupPage.partPath]);
  if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,'pptx-ui-021-layer-order-reopened.pptx'));
  await reopenSavedOffice(geometry,page(1));
  await g.edit();
  await choose(2);
  assert.deepEqual(await liveOrder(),desired);
  await g.present();
  const staged = await evaluate(`Array.from(${ui(stage)}.children,node=>node.dataset.presentationShape).filter(id=>${JSON.stringify(desired)}.includes(id))`);
  assert.deepEqual(staged,desired);
  await shot('pptx-ui-021-reopened-layer-order-in-show');
  await g.cancel();
  await until(() => evaluate('!' + ui(stage)),'return from actual playback');

  await toggleMax(false);
  await g.open(pictures);
  const image = (await g.deck()).slides[0].elements.find(item=>item.name==='Gauge original');
  assert.ok(image);
  const imageState = await pose();
  await open(await point(1,image.id),'在画布上裁剪');
  assert.equal(await evaluate('Boolean(' + ui(item('编辑文字')) + ')'),false);
  await mouseClick(item('在画布上裁剪'));
  await g.wait('.office-slide-crop-box','dispatch the image-specific context action from the pointer');
  await g.cancel();
  assert.deepEqual(await pose(),imageState);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-ui-021-context-menu-proof.json'),JSON.stringify({
    hit,initialMenu,edge,flipped,paperCommands,disabledReason:reason,originalOrder,desired,staged,changed,
  },null,2)+'\n');
  passed('PPTX-UI-021 native canvas and thumbnail context targeting, disabled reasons, keyboard submenu, two-edge placement and playback');
}
