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
import { commitSlideText, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const pictures = 'pptx-06-embedded-pictures-and-links.pptx';
const grouped = 'pptx-40-master-colors-and-backgrounds.pptx';
const keyboard = 'Keyboard dispatch.pptx';
const title = 'Embedded artwork and links';
const secondTitle = 'Picture size and selection';
const keyText = 'Keyboard-only native dispatch approval';
const main = '.office-workspace .office-center > .document-body';
const page = index => main + ' .slide-surface[data-document-page="' + index + '"]';
const ribbon = '.document-ribbon:not([hidden])';
const reading = '.document-reading-controls:not([hidden])';
const companion = '.office-slide-companion[open]';
const companionPage = index => companion + ' .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const sourcePage = reading + ' input[aria-label="页码"]';
const sheet = '.office-slide-sorter[open]';
const closeLabel = ' button[aria-label="关闭"]';
const mode = '.document-mode[aria-label="编辑"]';
const stageColor = 'rgb(213, 229, 213)';
export const pptxCompanionSorterFixtures = [pictures, grouped];

export async function checkPptxCompanionSorterDesktop(context) {
  const { project, host, activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate, valueOf, ui, click, hit,
    toggleMax, resize, until, shot, call, passed, savedChecklistSamples } = context;
  const wait = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const seen = (selector, text) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text);
  const style = (target, property) => evaluate('getComputedStyle(' + ui(target) + ')[' + JSON.stringify(property) + ']');
  const edit = () => hit('edit the active native presentation', mode);
  const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
  const status = id => host.runtime.dispatch('document.status', { id });
  const source = name => readFileSync(join(project, name));
  const capture = (name, artifact) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, artifact));
  };

  await resize(1580, 970);
  await openOffice(pictures, page(1));
  await seen(page(1), title);
  await hit('open an independent window on the same source document', reading + ' button[aria-label="打开第二视图"]');
  await seen(companionPage(1), title);
  const next = companion + ' button[aria-label="下一页"]:not(:disabled)';
  await hit('navigate the independent presentation viewer', next);
  await seen(companionPage(2), secondTitle);
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(companion + ' .document-pages > .slide-surface')}),
    surface => Number(surface.dataset.documentPage))`), [2]);
  await until(() => evaluate(`Array.from(${ui(companionPage(2))}.querySelectorAll("img")).some(image => image.naturalWidth > 0)`),
    'paint the source embedded image in its independent viewer');
  assert.equal(await evaluate(ui(sourcePage) + '.value'), '1');
  await seen(page(1), title);
  assert.equal(await evaluate(ui(companion) + '.dataset.slideCompanionPage'), '2');
  const id = await activeDocument();
  const old = source(pictures);
  await edit();
  await hit('select the native slide in the editable main window', '.office-nav [data-slide-number="2"]');
  await hit('open the live Design controls', tab('设计'));
  await valueOf(ribbon + ' input[aria-label="背景颜色"]', '#d5e5d5');
  await until(async () => await style(companionPage(2), 'backgroundColor') === stageColor,
    'preview the native source revision in the companion independently');
  assert.equal(await evaluate(ui(companion) + '.dataset.slideCompanionPage'), '2');
  assert.ok((await status(id)).dirty);
  assert.deepEqual(source(pictures), old);
  await shot('checklist-pptx-companion-live-native-source');
  await hit('close the companion window without leaving the editor', companion + closeLabel);
  await seen(page(2), secondTitle);
  assert.equal(await activeDocument(), id);
  await saveDocument();
  await reopenSavedOffice(pictures, page(1));
  await seen(page(1), title);
  await hit('reopen the companion on the newly saved native presentation', reading + ' button[aria-label="打开第二视图"]');
  await hit('page to the saved second slide independently', next);
  await until(async () => await style(companionPage(2), 'backgroundColor') === stageColor, 'render the persisted native source color');
  assert.equal(await evaluate(ui(sourcePage) + '.value'), '1');
  await hit('leave only the main editor after reviewing the copy', companion + closeLabel);
  capture(pictures, 'pptx-06-companion-reopened-native-background.pptx');
  passed('PPTX-E039');
  await toggleMax(false);

  await openOffice(grouped, page(1));
  const setTheme = async label => {
    await hit('open management preferences', '#activity button[aria-label="管理中心"]');
    if (await evaluate('Boolean(' + ui('.management-home button[aria-label="设置"]') + ')')) {
      await hit('open the existing application settings', '.management-home button[aria-label="设置"]');
    }
    await hit('show General preferences', '.settings-tabs button[aria-label="常规"]');
    await hit('use the ' + label + ' app appearance', '.theme-options button[aria-label=' + JSON.stringify(label) + ']');
    await hit('persist the app preferences', '.management-footer .primary-button');
    const expected = label === '浅色' ? 'light' : 'dark';
    await until(() => evaluate(`document.documentElement.dataset.theme === ${JSON.stringify(expected)}`),
      'apply the persisted app theme');
    await hit('return to the current presentation', '.management-header button[aria-label="关闭管理中心"]');
  };
  const paintedPixel = async (selector, point) => {
    const clip = await evaluate(`(() => {
      const r = ${ui(selector)}.getBoundingClientRect();
      return { x: Math.round(r.left + r.width * ${point.x}), y: Math.round(r.top + r.height * ${point.y}), width: 1, height: 1, scale: 1 };
    })()`);
    const { data } = await call('Page.captureScreenshot', { format: 'png', clip, captureBeyondViewport: true, fromSurface: true });
    const image = await loadImage(Buffer.from(data, 'base64'));
    const context = createCanvas(1, 1).getContext('2d');
    context.drawImage(image, 0, 0);
    return [...context.getImageData(0, 0, 1, 1).data];
  };
  await setTheme('浅色');
  await wait(page(1), 'show the native presentation after an actual light-theme preference change');
  const light = await style(page(1), 'backgroundColor');
  const point = await until(() => evaluate(`(() => {
    const paper = ${ui(page(1))};
    const bounds = paper.getBoundingClientRect();
    const shapes = [...paper.querySelectorAll('.slide-shape')].map(shape => shape.getBoundingClientRect());
    for (const y of [.08, .24, .52, .76, .92]) for (const x of [.08, .24, .52, .76, .92]) {
      const left = bounds.left + bounds.width * x, top = bounds.top + bounds.height * y;
      if (!shapes.some(rect => left >= rect.left - 2 && left <= rect.right + 2 && top >= rect.top - 2 && top <= rect.bottom + 2)
          && paper.contains(document.elementFromPoint(left, top))) return { x, y };
    }
  })()`), 'find a visible authored background pixel outside all slide objects');
  const reference = await paintedPixel(page(1), point);
  assert.equal(light, 'rgb(203, 233, 242)');
  assert.deepEqual(reference, [203, 233, 242, 255]);
  await setTheme('深色');
  await wait(page(1), 'show the same native page under the dark app appearance');
  assert.equal(await evaluate('document.documentElement.dataset.theme'), 'dark');
  assert.equal(await style(page(1), 'backgroundColor'), light);
  assert.deepEqual(await paintedPixel(page(1), point), reference);
  await shot('checklist-pptx-dark-native-color');
  passed('PPTX-V122');

  const archive = unzipSync(source(grouped));
  await edit();
  await hit('open the native view controls', tab('视图'));
  await hit('open the presentation sorter grid', ribbon + ' button[aria-label="幻灯片浏览"]');
  const rows = sheet + ' [role=option][data-sorter-slide]';
  const selection = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(rows + '[aria-selected=true]')})).map(card => card.dataset.sorterSlide)`);
  await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(rows) + ').length === 6'),
    'build six native slide cards in the sorter');
  await wait(rows + ' .slide-surface .slide-shape', 'paint native shape thumbnails inside the grid');
  const ids = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(rows)}), card => card.dataset.sorterSlide)`);
  const option = index => rows + '[data-sorter-slide=' + JSON.stringify(ids[index]) + ']';
  await hit('select the second native slide card', option(1));
  await evaluate(ui(option(4)) + '.dispatchEvent(new MouseEvent("click",{bubbles:true,shiftKey:true}))');
  assert.deepEqual(await selection(), ids.slice(1, 5));
  await evaluate(ui(option(2)) + '.dispatchEvent(new MouseEvent("click",{bubbles:true,ctrlKey:true}))');
  await evaluate(ui(option(3)) + '.dispatchEvent(new MouseEvent("click",{bubbles:true,ctrlKey:true}))');
  assert.deepEqual(await selection(), [ids[1], ids[4]]);
  await seen(sheet + ' [role=status]', '已选择 2 页');
  await shot('checklist-pptx-sorter-selected-range');
  await hit('apply a single native visibility operation to the two chosen pages', sheet + ' button[aria-label="隐藏所选"]:not(:disabled)');
  await until(() => evaluate(`[${ui(option(1))},${ui(option(4))}].every(row => row?.dataset.hiddenSlide === "true")`),
    'mark exactly the two selected native slides as hidden');
  assert.equal(await evaluate(ui(option(2)) + '.dataset.hiddenSlide'), 'false');
  const gridId = await activeDocument();
  assert.ok((await status(gridId)).dirty);
  await hit('close the sorter while retaining its native update', sheet + closeLabel);
  await saveDocument();
  const written = unzipSync(source(grouped));
  const visited = new Set(['ppt/slides/slide2.xml', 'ppt/slides/slide5.xml']);
  for (const path of visited) assert.match(Buffer.from(written[path]).toString(), /<p:sld\b[^>]*show="0"/u);
  for (const [path, bytes] of Object.entries(archive)) if (!visited.has(path)) assert.deepEqual(written[path], bytes, path);
  await reopenSavedOffice(grouped, page(1));
  await edit();
  await hit('verify the saved page states in the native view controls', tab('视图'));
  await hit('reopen the grid from the saved PPTX', ribbon + ' button[aria-label="幻灯片浏览"]');
  await until(() => evaluate(`[${ui(option(1))},${ui(option(4))}].every(row => row?.dataset.hiddenSlide === "true")`),
    'reopen the same associated native IDs from disk');
  await shot('checklist-pptx-sorter-native-save-reopen');
  await hit('return to the main view', sheet + closeLabel);
  capture(grouped, 'pptx-40-sorter-native-batch-reopened.pptx');
  passed('PPTX-E040');
  await toggleMax(false);

  const path = join(project, keyboard);
  copyFileSync(join(project, pictures), path);
  const explorer = '.file-list[aria-label]';
  if (!(await evaluate('Boolean(' + ui(explorer) + ')'))) await hit('restore the file list for the keyboard demonstration', '#activity [data-rail-view="files"]');
  const workspace = host.runtime.snapshot().workspaces.find(item => item.path === project);
  assert.ok(workspace);
  await valueOf('select[aria-label="文件工作区"]', workspace.id);
  const target = '.file-row[data-path=' + JSON.stringify(path) + ']';
  await wait(target, 'show the same existing file tree entry before the keyboard-only flow');
  async function key(value, modifiers = 0) {
    const codes = { Tab: 9, Enter: 13, F2: 113, a: 65, s: 83 };
    const payload = { key: value, code: value.length === 1 ? 'Key' + value.toUpperCase() : value,
      windowsVirtualKeyCode: codes[value], modifiers,
      ...(value === 'Enter' ? { text: '\r', unmodifiedText: '\r' } : {}) };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...payload });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...payload });
  }
  async function tabTo(selector) {
    for (let step = 0; step < 190; step++) {
      if (await evaluate('document.activeElement?.matches(' + JSON.stringify(selector) + ')')) return;
      await key('Tab');
    }
    const state = await evaluate(`(() => {
      const target = ${ui(selector)};
      return { mounted: Boolean(target), hidden: !target?.getClientRects().length,
        inInertRegion: Boolean(target?.closest('[inert]')), focused: document.activeElement?.outerHTML.slice(0, 160) };
    })()`);
    throw new Error('Keyboard focus could not reach ' + selector + ' ' + JSON.stringify(state));
  }
  await evaluate(ui(explorer) + '.focus()');
  await tabTo(target);
  await key('Enter');
  await wait('.tab[data-active=true] button.title[aria-label=' + JSON.stringify(keyboard) + ']',
    'open the keyboard-selected file in its own active tab');
  await seen(page(1), title);
  const keyboardId = await activeDocument();
  const opened = await status(keyboardId);
  assert.equal(opened.path, path);
  if (opened.mode === 'read') {
    await tabTo(mode);
    await key('Enter');
  }
  const editable = page(1) + ' [data-slide-shape="2"]';
  await wait(editable, 'show an editable native shape opened exclusively by keyboard');
  await tabTo(editable);
  await key('F2');
  await wait(slideTextEditor, 'open the native inline editor with F2');
  const modifier = process.platform === 'darwin' ? 4 : 2;
  await key('a', modifier);
  await call('Input.insertText', { text: keyText });
  await commitSlideText(context);
  await seen(page(1), keyText);
  assert.ok((await status(keyboardId)).dirty);
  await tabTo('.office-quick-actions button[aria-label="保存"]');
  await key('Enter');
  await until(async () => !(await status(keyboardId)).dirty, 'save the keyboard-authored edit using the keyboard alone');
  const committed = unzipSync(readFileSync(path));
  assert.match(Buffer.from(committed['ppt/slides/slide1.xml']).toString(), new RegExp(keyText, 'u'));
  const activeClose = '.tab[data-active=true] button.tab-close';
  await tabTo(activeClose);
  await key('Enter');
  await until(() => evaluate('!' + ui('.tab button.title[aria-label=' + JSON.stringify(keyboard) + ']')), 'close the saved keyboard-only presentation tab');
  await host.runtime.dispatch('document.discard', { id: keyboardId });
  await tabTo(target);
  await key('Enter');
  await seen(page(1), keyText);
  assert.notEqual(await activeDocument(), keyboardId);
  capture(keyboard, 'pptx-06-keyboard-native-edit-reopened.pptx');
  await shot('checklist-pptx-keyboard-native-save-reopen');
  passed('PPTX-V124');
}
export const pptxTileFixtures = [pictures];

export async function checkPptxTilingDesktop(context) {
  const { activeDocument, host, openOffice, evaluate, hit, mouseClick, resize, ui, until, passed, savedChecklistSamples } = context;
  await resize(1640, 980);
  await openOffice(pictures, page(1));
  await hit('edit slides', mode);
  const id = await activeDocument();
  const status = () => host.runtime.dispatch('document.status', { id });
  const initial = await status();
  await hit('view', ribbon + ' [role=tab][aria-label="视图"]');
  const tool = name => hit(name, ribbon + ' button[aria-label="' + name + '"]');
  await tool('打开第二视图');
  await hit('go to second page', companion + ' button[aria-label="下一页"]');
  const unchanged = async () => {
    await until(() => evaluate(`${ui(page(1))}?.textContent.includes(${JSON.stringify(title)}) &&
      ${ui(companionPage(2))}?.textContent.includes(${JSON.stringify(secondTitle)})`), 'independent pages');
    assert.equal((await status()).revision, initial.revision);
  };
  const bounds = selector => evaluate(ui(selector) + '.getBoundingClientRect().toJSON()');
  const evidence = [];
  for (const [name, layout] of [['水平平铺', 'horizontal'], ['垂直平铺', 'vertical'], ['层叠', 'cascade']]) {
    await tool('重排窗口');
    await hit(name, '.menu [role=menuitem][aria-label="' + name + '"]');
    await until(() => evaluate(ui(companion) + '?.dataset.arrangement==="' + layout + '"'), 'arrange ' + layout);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
    await unchanged();
    const a = await bounds(main), b = await bounds(companion);
    const focus = await evaluate(ui(companion) + '.contains(document.activeElement)');
    evidence.push({ name, a, b, focus });
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'window-layouts.json'), JSON.stringify(evidence));
    assert.ok(focus && a.width >= 200 && b.width >= 200 && a.height >= 140 && b.height >= 140);
    if (layout === 'horizontal') assert.ok(a.bottom <= b.top + 1 && Math.abs(a.left - b.left) < 2);
    if (layout === 'vertical') assert.ok(a.right <= b.left + 1 && Math.abs(a.top - b.top) < 45);
    if (layout === 'cascade') {
      const bar = '.office-slide-primary-title';
      assert.ok((await bounds(bar)).bottom <= b.top && b.left > a.left && a.bottom > b.top);
      await mouseClick(bar);
      assert.equal(await evaluate(ui('.office-center') + '.dataset.slideFront'), 'first');
      const corner = { x: Math.round(b.right - 20), y: Math.round(b.top + b.height / 2) };
      await context.call('Input.dispatchMouseEvent', { type:'mousePressed', button:'left', buttons:1, clickCount:1, ...corner });
      await context.call('Input.dispatchMouseEvent', { type:'mouseReleased', button:'left', buttons:0, clickCount:1, ...corner });
      await until(() => evaluate(ui('.office-center') + '.dataset.slideFront==="second"'), 'raise the companion');
    }
  }
  await hit('close the companion', companion + closeLabel);
  await until(() => evaluate('!' + ui(companion) + ' && !' + ui('.office-slide-primary-title')), 'restore independent window');
  assert.equal((await status()).revision, initial.revision);
  assert.ok(await evaluate(ui(page(1)) + '.textContent.includes(' + JSON.stringify(title) + ')'));
  passed('U-J12 U-J19–21');
}
