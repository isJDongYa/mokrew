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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { slideFormatInput } from './check-pptx-text-input.mjs';

const fixture = 'pptx-18-canvas-geometry-and-groups.pptx';
export const pptxVisualThemeFixtures = [fixture];

export async function applyLiveWorkbenchTheme({ host, evaluate, until }, theme) {
  await host.runtime.dispatch('settings.set', { values: { appearance: { theme } } });
  await until(() => evaluate(`document.documentElement.dataset.theme === ${JSON.stringify(theme)}`),
    'receive the persisted ' + theme + ' appearance change in the open workbench');
}

export async function switchDesktopTheme({ hit, evaluate, until, ui }, name, theme) {
  const button = (scope, label) => scope + ' button[aria-label=' + JSON.stringify(label) + ']';
  await hit('open the workbench management center', '#activity [data-rail-view="account"]');
  await hit('open workbench Settings', button('.management-home', '设置'));
  await hit('view the default appearance controls', button('.settings-tabs', '常规'));
  await hit('choose the workbench theme', button('.theme-options', name));
  await hit('apply the desktop theme settings', '.management-footer .primary-button');
  await until(() => evaluate(`document.documentElement.dataset.theme === ${JSON.stringify(theme)}`), 'apply the selected theme to the real workbench');
  await hit('return to the same open document', button('.management-header', '关闭管理中心'));
  await until(() => evaluate('!' + ui('.management-header button[aria-label="关闭管理中心"]')), 'close the management center');
}

export async function checkPptxVisualThemeDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, resize, shot, ui, until } = context;
  const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape = page + ' [data-slide-shape="4"]';
  const selected = shape + '.office-active-object';
  const ribbon = '.document-ribbon:not([hidden])';
  const show = '.office-slideshow[open]';
  const stage = show + ' .office-slideshow-viewport';
  const button = (scope, name) => scope + ' button[aria-label=' + JSON.stringify(name) + ']';
  const path = join(project, fixture);
  const source = readFileSync(path);
  const colors = () => evaluate(`(() => {
    const surface = ${ui(page)};
    const target = ${ui(selected)};
    const handle = target.querySelector('.office-slide-resize-handle');
    const styles = node => getComputedStyle(node);
    return {
      outline: styles(target).outlineColor,
      handle: getComputedStyle(handle, '::before').backgroundColor,
      canvas: styles(surface.closest('.document-body')).backgroundColor,
      ribbon: styles(${ui(ribbon)}).backgroundColor,
      background: styles(surface).backgroundColor,
      shapes: [...surface.querySelectorAll('.office-slide-geometry path')].map(node => [styles(node).fill, styles(node).stroke]),
      text: [...surface.querySelectorAll('.slide-text-paragraph span')].map(node => [node.textContent, styles(node).color]),
    };
  })()`);
  const fontColors = async theme => {
    const font = slideFormatInput('字体');
    const popup = '.slide-format-options[aria-label="字体"]';
    await mouseClick(font + ' + .slide-format-toggle');
    await until(() => evaluate(`Boolean(${ui(popup)})`), 'show the font list in the ' + theme + ' workbench');
    const colors = await evaluate(`({
      field: getComputedStyle(${ui(font)}.parentElement).backgroundColor,
      list: getComputedStyle(${ui(popup)}).backgroundColor,
      content: getComputedStyle(${ui(popup + ' [role=option]')}).color,
    })`);
    await shot('pptx-ui-017-font-list-' + theme);
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    }
    await until(() => evaluate(`!${ui(popup)} && ${ui(selected)}?.contains(document.activeElement)`), 'close the list and refocus the same shape');
    return colors;
  };
  const showCapture = async theme => {
    await hit('open the slideshow ribbon', ribbon + ' [role="tab"][aria-label="放映"]');
    await hit('start the actual presentation', button(ribbon, '从头放映'));
    const canvas = stage + ' .slide-surface';
    await until(() => evaluate(`Boolean(${ui(canvas)}?.querySelector('.office-slide-geometry'))`), 'paint the first native slide on the stage');
    assert.equal(await evaluate(`${ui(canvas)}.querySelectorAll('.office-slide-resize-handles, .office-slide-marquee').length`), 0);
    // Compare the actual viewport when the floating presenter controls have
    // faded out. Their theme-dependent edge can overlap the bottom of the slide.
    const controls=show+' .office-slideshow-controls';
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:733,y:325});
    await until(()=>evaluate('getComputedStyle('+ui(controls)+').opacity==="0"'),'wait for the presenter controls to fade');
    await shot('pptx-ui-038-slideshow-' + theme);
    const clip = await evaluate(`(() => {
      const {x, y, width, height} = ${ui(stage)}.getBoundingClientRect();
      return {x: Math.ceil(x), y: Math.ceil(y), width: Math.floor(width) - 1, height: Math.floor(height) - 1, scale: 1};
    })()`);
    const capture = await call('Page.captureScreenshot', { format: 'png', clip });
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:750,y:340});
    await until(()=>evaluate('getComputedStyle('+ui(controls)+').opacity==="1"'),'restore presenter controls');
    await hit('end the slideshow', button(show, '关闭'));
    await until(() => evaluate('!' + ui(show) + ' && Boolean(' + ui(selected) + ')'), 'return to the selected slide object');
    return Buffer.from(capture.data, 'base64');
  };

  await resize(1560, 970);
  await switchDesktopTheme(context, '深色', 'dark');
  await openOffice(fixture, page);
  await hit('enter the presentation editor', '.document-mode[aria-label="编辑"]');
  await hit('select an authored shape', shape);
  await evaluate(ui(shape) + '.focus()');
  for (const type of ['keyDown', 'keyUp']) {
    await call('Input.dispatchKeyEvent', { type, key: 'ArrowRight', code: 'ArrowRight', windowsVirtualKeyCode: 39 });
  }
  const id = await activeDocument();
  const state = () => host.runtime.dispatch('document.status', { id });
  const dirty = await until(async () => { const current = await state(); return current.dirty && current }, 'keep a pending native change during theme switches');
  const dark = await colors();
  assert.equal(dark.outline, 'rgb(132, 70, 28)');
  assert.equal(dark.handle, 'rgb(246, 238, 226)');
  await shot('pptx-ui-038-editor-dark');
  const darkFont = await fontColors('dark');
  const darkStage = await showCapture('dark');
  await hit('return to the Home ribbon before the theme comparison', ribbon + ' [role="tab"][aria-label="开始"]');

  await switchDesktopTheme(context, '浅色', 'light');
  await until(() => evaluate('Boolean(' + ui(selected) + ')'), 'preserve the selected shape after changing appearance');
  assert.equal(await activeDocument(), id);
  assert.equal((await state()).revision, dirty.revision);
  assert.equal((await state()).dirty, true);
  await evaluate(ui(selected) + '.focus({preventScroll:true})');
  const light = await colors();
  assert.equal(light.outline, 'rgb(146, 71, 17)');
  assert.equal(light.handle, 'rgb(255, 249, 240)');
  assert.notEqual(light.canvas, dark.canvas);
  assert.notEqual(light.ribbon, dark.ribbon);
  assert.deepEqual(light.shapes, dark.shapes);
  assert.deepEqual(light.text, dark.text);
  assert.equal(light.background, dark.background);
  await shot('pptx-ui-038-editor-light');
  const lightFont = await fontColors('light');
  for (const component of ['field', 'list', 'content']) assert.notEqual(lightFont[component], darkFont[component]);
  assert.deepEqual(await colors(), light);
  assert.deepEqual(await showCapture('light'), darkStage);
  assert.deepEqual(readFileSync(path), source);
  passed('PPTX-UI-038 editor and stage theme colors');
}
