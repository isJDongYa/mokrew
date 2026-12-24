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
import { join } from 'node:path';
import { writeFileSync } from 'node:fs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const name = 'pptx-18-canvas-geometry-and-groups.pptx';
export const pptxTooltipFixtures = [name];
const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const drawing = paper + ' [data-slide-shape="4"]';
const body = '.document-body';
const hint = '.workbench-hint[role=tooltip]';
const readout = '.office-slide-gesture-readout';
const control = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const ribbon = '.document-ribbon:not([hidden]) ';

export async function checkPptxTooltipsDesktop(context) {
  const { call, evaluate, mouseClick, mousePoint, passed, resize, savedChecklistSamples, shot, ui, until } = context;
  const g = pptxGuideDesktopDriver(context);
  const mac = process.platform === 'darwin';
  const shortcut = mac?'⌘':'Ctrl+';
  const state = async () => {
    const { cursor,revision } = await g.status();
    return {cursor,revision};
  };
  const visible = selector => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)');
  const hover = point => call('Input.dispatchMouseEvent', {type:'mouseMoved', ...point});
  async function expectHint(selector,text) {
    await hover(await mousePoint(selector));
    await until(() => evaluate(ui(hint) + '?.textContent === ' + JSON.stringify(text)), 'display the appropriate button hint ' + text);
    const box = await g.box(hint);
    const screen = await evaluate('({w:innerWidth,h:innerHeight})');
    assert.ok(box.left>=5 && box.top>=5 && box.right<=screen.w-5 && box.bottom<=screen.h-5);
  }
  const reading = () => evaluate(ui(readout) + '?.textContent');

  await resize(1590,960);
  await g.open(name);
  await g.tab('开始');
  const original = await g.drawing('4');
  const before = await state();
  const source = await g.hitShape('4');
  await g.mouse('mousePressed',source);
  await g.mouse('mouseReleased',source);
  await g.wait(drawing+'.office-active-object','activate the native geometry with a real pointer click');
  const angleHint = await evaluate(ui(drawing + ' button[aria-label="拖动旋转对象"]') + '.title');
  assert.match(angleHint,/Shift.*15°/u);
  const frame = await g.box(body);
  await hover({x:frame.right-20,y:frame.bottom-15});
  await until(async () => !(await visible('#overlays .office-slide-quick-tools')), 'let the mini toolbar clear before entering the ribbon');
  await expectHint('.office-quick-actions '+control('保存'),'保存 · '+shortcut+'S');
  await expectHint(ribbon+control('复制')+':not(:disabled)','复制 · '+shortcut+'C');
  await shot('pptx-ui-023-ribbon-shortcut-hint');
  await g.tab('插入');
  await expectHint(ribbon+control('形状'),'形状 · 按住 Shift 绘制等宽高形状。按住 '+(mac?'Option':'Alt')+' 从中心绘制。');
  await shot('pptx-ui-023-drawing-modifier-hint');
  await g.tab('放映');
  await expectHint(ribbon+control('从当前页放映'),'从当前页放映');
  await g.tab('开始');

  const grab = await g.hitShape('4');
  const viewport = await g.box(body);
  const center = {x:viewport.left+viewport.width*.52,y:viewport.top+viewport.height*.47};
  const edge = {x:viewport.right-9,y:viewport.bottom-9};
  await g.mouse('mousePressed',grab);
  await g.mouse('mouseMoved',center,1);
  const interior = await until(async () => {
    const text = await reading();
    if (!text) return;
    const box = await g.box(readout);
    if (Math.abs(box.left-center.x-17)<1 && Math.abs(box.top-center.y-15)<1) return {text,box};
  },'anchor the live coordinates to the right and below the pointer in the interior');
  await g.mouse('mouseMoved',edge,1);
  const flipped = await until(async () => {
    const text = await reading();
    if (!text || text===interior.text) return;
    const box = await g.box(readout);
    return box.right<edge.x-16 && box.bottom<edge.y-14 && {box,text};
  },'flip the live numeric readout to the upper left at the canvas corner');
  assert.ok(flipped.box.left>=viewport.left+5 && flipped.box.top>=viewport.top+5);
  assert.match(flipped.text,/^X .+ · Y .+ pt$/u);
  assert.equal(await evaluate(`(() => {
    const node = ${ui(readout)}, box = node.getBoundingClientRect();
    return getComputedStyle(node).pointerEvents === 'none' && !node.contains(document.elementFromPoint(box.left+8,box.top+7));
  })()`),true);
  await shot('pptx-ui-023-live-readout-flipped');
  await g.cancel();
  assert.equal(await visible(readout),false);
  await g.mouse('mouseReleased',edge,1);
  assert.deepEqual(await state(),before);

  await mouseClick('.slide-status-tools ' + control('适应整页'));
  await g.nextFrame();
  const next = await g.hitShape('4');
  await g.mouse('mousePressed',next);
  await g.mouse('mouseMoved',{x:next.x+35,y:next.y+21},1);
  await g.wait(readout,'show the readout in a second gesture');
  await g.mouse('mouseMoved',next,1);
  await g.mouse('mouseReleased',next,1);
  assert.equal(await visible(readout),false);
  assert.deepEqual(await state(),before);
  assert.deepEqual((await g.drawing('4')).bounds,original.bounds);

  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-ui-023-tooltip-proof.json'),JSON.stringify({
    center,edge,viewport,interior,flipped,angleHint,revision:before.revision,
  },null,2)+'\n');
  passed('PPTX-UI-023 button hints, live coordinates at both edges, click-through and immediate dismissal');
}
