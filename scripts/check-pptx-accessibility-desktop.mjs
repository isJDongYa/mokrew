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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const fixture = 'pptx-42-notes-and-handout-masters.pptx';
export const pptxAccessibilityFixtures = [fixture];

export async function checkPptxAccessibilityDesktop(context) {
  const { call, evaluate, hit, mouseClick, passed, project, resize, savedChecklistSamples, shot, ui, until } = context;
  const { deck, status, open, tab, tool, wait, nextFrame, mouse, hitShape } = pptxGuideDesktopDriver(context);
  const canvas = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const notes = '.office-notes:not([hidden]) textarea';
  const properties = '.office-properties:not([hidden])';
  const thumbnail = '.office-nav [data-slide-number="1"][aria-current="page"]';
  const ribbon = '.document-ribbon:not([hidden]) [role="tab"][aria-selected="true"]';
  const nativeKeys = [];
  const key = async (key, code, modifiers = 0, repeat = false) => {
    const data = { key, code: key, windowsVirtualKeyCode: code, modifiers };
    await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...data });
    if (repeat) await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...data, autoRepeat: true });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...data });
  };
  const active = selector => until(() => evaluate(`document.activeElement === ${ui(selector)}`), 'focus ' + selector);
  const style = selector => evaluate(`(() => {
    const node = ${ui(selector)}, css = getComputedStyle(node);
    return { focusVisible: node.matches(':focus-visible'), width: css.outlineWidth, style: css.outlineStyle,
      color: css.outlineColor, role: node.getAttribute('role'), label: node.getAttribute('aria-label') };
  })()`);
  const moveFocus = async (area, selector, backwards = false, repeat = false) => {
    await key('F6', 117, backwards ? 8 : 0, repeat);
    await active(selector);
    nativeKeys.push({ area, backwards, ...(await style(selector)) });
  };
  const source = readFileSync(join(project, fixture));
  await resize(1640, 980);
  await open(fixture);
  const item = (await deck()).slides[0];
  const model = await deck();
  const hiddenIndex = model.slides.findIndex(item => item.hidden) + 1;
  const titled = item.elements.find(shape => shape.placeholder?.type === 'title');
  const shape = canvas + ' [data-slide-shape="' + titled.id + '"]';
  await mouseClick(thumbnail);
  const point = await hitShape(titled.id);
  await mouse('mousePressed', point);
  await mouse('mouseReleased', point);
  await wait(shape + '.office-active-object', 'select the actual canvas title before cycling focus');
  await tab('视图');
  await tool('属性窗格');
  await wait(properties + ' .office-slide-geometry-fields', 'show the numeric properties alongside the canvas');
  if (!await evaluate(`Boolean(${ui(notes)})`)) await tool('显示讲者备注');
  await wait(notes, 'keep the real native speaker notes available in their own focus region');
  const width = properties + ' input[aria-label="宽（pt）"]';
  await mouseClick(width);
  await active(width);
  const newPoint = await hitShape(titled.id);
  await mouse('mousePressed', newPoint);
  await mouse('mouseReleased', newPoint);
  await active(shape);
  const before = await status();
  await moveFocus('speaker notes', notes, false, true);
  await moveFocus('properties', width);
  await moveFocus('ribbon', ribbon);
  await moveFocus('slide thumbnail', thumbnail);
  await moveFocus('canvas title', shape);
  await moveFocus('reverse thumbnail', thumbnail, true);
  await moveFocus('reverse ribbon', ribbon, true);
  assert.equal((await status()).revision, before.revision);
  assert.ok(nativeKeys.some(entry => entry.focusVisible && parseFloat(entry.width) >= 1));
  const hidden = '.office-nav [data-slide-number="' + hiddenIndex + '"]';
  assert.ok(hiddenIndex > 0);
  const hiddenLabel = await evaluate(`${ui(hidden)}.getAttribute('aria-label')`);
  assert.match(hiddenLabel, /隐藏/u);
  const accessible = (await call('Accessibility.getFullAXTree')).nodes;
  assert.ok(accessible.some(node => node.role?.value === 'button' && node.name?.value === hiddenLabel));
  assert.ok(accessible.some(node => node.role?.value === 'textbox' && node.name?.value === nativeKeys[0].label));
  assert.ok(accessible.some(node => node.role?.value === 'spinbutton' && node.name?.value === '宽（pt）'));

  await call('Emulation.setEmulatedMedia', { features: [
    { name: 'forced-colors', value: 'active' }, { name: 'prefers-reduced-motion', value: 'reduce' },
  ] });
  await until(() => evaluate(`matchMedia('(forced-colors: active)').matches && matchMedia('(prefers-reduced-motion: reduce)').matches`),
    'apply browser high contrast and reduced motion to the actual desktop rendering');
  await moveFocus('high contrast properties', width, true);
  await nextFrame();
  const contrast = await style(width);
  assert.equal(contrast.focusVisible, true);
  assert.ok(parseFloat(contrast.width) >= 1 && contrast.style !== 'none');
  await shot('pptx-ui-040-keyboard-focus-in-high-contrast');
  await call('Emulation.setEmulatedMedia', { features: [] });

  await tab('视图');
  await tool('幻灯片母版');
  const master = '.office-nav button[data-master-kind="master"]';
  const layout = '.office-nav button[data-master-kind="layout"]';
  await wait(master, 'show the native master hierarchy');
  const masterNames = await evaluate(`[${ui(master)},${ui(layout)}].map(node => ({
    label: node.getAttribute('aria-label'), level: node.getAttribute('aria-level'), type: node.dataset.masterKind,
  }))`);
  assert.deepEqual(masterNames.map(item => item.type), ['master', 'layout']);
  assert.deepEqual(masterNames.map(item => item.level), ['1', '2']);
  assert.ok(masterNames.every(item => item.label));
  await mouseClick(ribbon);
  await moveFocus('master tree', master);
  await key('ArrowRight',39);
  await active(layout);
  await key('ArrowLeft',37);
  await active(master);
  await tool('关闭母版视图');
  await wait(shape, 'return to the same native title after inspecting master hierarchy');
  await tab('放映');
  await mouseClick('.document-ribbon:not([hidden]) button[aria-label="演讲者视图"]');
  await wait('.form-popover select[aria-label="放映屏幕"]', 'present the actual native display choice');
  await mouseClick('.form-popover button[type=submit]');
  const show = '.office-slideshow[open]';
  const previous = show + ' button[aria-label="上一页"]';
  const next = show + ' button[aria-label="下一页"]';
  await wait(show + ' .office-presenter-notes', 'mount the actual presenter controls and its private notes');
  const presenterState = await evaluate(`[${ui(previous)},${ui(next)}].map(node => ({
    label: node.getAttribute('aria-label'), disabled: node.disabled,
  }))`);
  assert.deepEqual(presenterState, [{ label: '上一页', disabled: true }, { label: '下一页', disabled: false }]);
  await key('Escape',27);
  await until(() => evaluate(`!${ui(show)}`), 'return from the actual presenter with the Escape key');
  assert.deepEqual(readFileSync(join(project, fixture)), source);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-ui-040-accessibility-proof.json'), JSON.stringify({
    nativeKeys, hiddenLabel, contrast, masterNames, presenterState, unchangedRevision: before.revision,
  }, null, 2) + '\n');
  passed('PPTX-UI-040 desktop keyboard focus regions, accessibility names and hidden slide, contrast, master hierarchy and presenter controls');
}
