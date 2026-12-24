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
import { resizeEditorDock } from './desktop-dock.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixture = 'pptx-40-master-colors-and-backgrounds.pptx';
const titles = ['Layout color mapping', 'Local placeholder position', 'Master strip hidden',
  'Sunset palette', 'Local background', 'Master paper fallback'];
const viewport = '.office-workspace .office-center > .document-body';
const page = number => viewport + ' .slide-surface[data-document-page="' + number + '"]';
const footer = '.editor-toolbar .slide-status-tools:not([hidden])';
const reader = '.document-reading-controls:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const sorter = '.office-slide-sorter[open]';
const grid = sorter + ' [role=option][data-sorter-slide]';
const pageField = scope => scope + ' input[aria-label="页码"]';
const thumb = number => '.office-nav [data-slide-number="' + number + '"]';
const button = (scope, label) => scope + ' button[aria-label=' + JSON.stringify(label) + ']';
const zoomField = scope => scope + ' input[data-zoom]';
export const pptxSlideViewingFixtures = [fixture];

export async function checkPptxSlideViewingDesktop(context) {
  const { activeDocument, call, evaluate, host, mouseClick, mousePoint, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until } = context;
  const wait = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const activate = async (selector, description) => {
    await wait(selector, description);
    await evaluate(ui(selector) + '.scrollIntoView({block:"nearest",inline:"nearest"})');
    await mouseClick(selector);
  };
  const press = async (name, code, windowsVirtualKeyCode, modifiers = 0) => {
    const key = { key: name, code, windowsVirtualKeyCode, modifiers };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...key });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...key });
  };
  const visible = scope => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(scope)}), page =>
    page.getClientRects().length ? Number(page.dataset.documentPage) : 0).filter(Boolean)`);
  const mounted = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(viewport + ' .document-pages .slide-surface[data-document-page]')}),
    surface => Number(surface.dataset.documentPage))`);
  const current = scope => evaluate(ui(pageField(scope)) + '?.value');
  const rendered = async (scope, number) => {
    await until(() => evaluate(`(() => {
      const slide = ${ui(page(number))};
      return ${ui(pageField(scope))}?.value === "${number}" && slide?.getClientRects().length
        && slide.innerText.includes(${JSON.stringify(titles[number - 1])});
    })()`), 'show the actual rendered slide ' + number);
  };
  const jump = async (scope, number) => {
    const field = ui(pageField(scope));
    await evaluate(field + '.focus();' + field + '.select()');
    await call('Input.insertText', { text: String(number) });
    await press('Enter', 'Enter', 13);
    await rendered(scope, number);
  };
  const edit = async () => {
    await activate('.document-mode[aria-label="编辑"]', 'open the native presentation editor');
    await wait(footer, 'show the page and zoom controls in the status bar');
  };
  const openSorter = async () => {
    await activate(ribbon + ' [role=tab][aria-label="视图"]', 'expose editor view commands');
    await activate(button(ribbon, '幻灯片浏览'), 'open the actual slide thumbnail grid');
    await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(grid) + ').length === 6'),
      'show all six ordered native slide cards');
    await wait(grid + ' .slide-surface .slide-shape', 'render the source shapes inside the grid');
  };
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const presentation = async () =>
    (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;

  const file = join(project, fixture);
  const original = readFileSync(file);
  await resize(1530, 930);
  await openOffice(fixture, page(1));
  const source = await presentation();
  assert.deepEqual(source.slides.map(slide => slide.id), ['256', '257', '258', '259', '260', '261']);
  assert.deepEqual(source.slides.map(slide => slide.hidden), [false, false, false, true, false, false]);
  assert.deepEqual(source.slides.map(slide => slide.name), titles);

  await activate(button(reader, '连续查看'), 'choose continuous presentation reading');
  const continuous = await visible(viewport + ' .slide-surface[data-document-page]');
  assert.deepEqual(continuous, [1, 2, 3, 4, 5, 6]);
  for (const number of continuous) await jump(reader, number);
  await shot('checklist-pptx-viewing-continuous-last-slide');
  await activate(button(reader, '单页查看'), 'choose single-page presentation reading');
  await rendered(reader, 6);
  assert.deepEqual(await mounted(), [6]);
  await evaluate(`window.previousPptxSurface = ${ui(page(6))}`);
  const selectedAfterMode = await current(reader);
  await jump(reader, 3);
  assert.deepEqual(await mounted(), [3]);
  assert.equal(await evaluate('window.previousPptxSurface.isConnected'), false);
  assert.equal(await evaluate('window.previousPptxSurface.childElementCount'), 0);
  await evaluate('delete window.previousPptxSurface');
  await evaluate(ui(viewport) + '.focus()');
  await press('PageDown', 'PageDown', 34);
  await rendered(reader, 4);
  await press('PageUp', 'PageUp', 33);
  await rendered(reader, 3);
  await press('ArrowRight', 'ArrowRight', 39);
  await rendered(reader, 4);
  await press('ArrowLeft', 'ArrowLeft', 37);
  await rendered(reader, 3);

  const navPane = '.office-nav:not([hidden])';
  if (!(await evaluate('Boolean(' + ui(navPane) + ')'))) {
    await activate(button(reader, '幻灯片导航'), 'show the slide navigation');
  }
  await activate(button(navPane, '缩略图'), 'display native slide thumbnails');
  await wait(thumb(2) + ' .slide-surface .slide-shape', 'paint the actual second slide thumbnail');
  await activate(thumb(2), 'open the actual slide from its thumbnail');
  await rendered(reader, 2);
  assert.equal(await evaluate(ui(thumb(2)) + '.getAttribute("aria-current")'), 'page');
  await activate(button(navPane, '大纲'), 'display the native slide outline');
  const named = thumb(5) + '[aria-label="Local background"]';
  await activate(named, 'pick the authored slide by its outline title');
  await rendered(reader, 5);
  await shot('checklist-pptx-viewing-outline-title');

  await activate(button(reader, '显示讲者备注'), 'open the speaker notes pane');
  const notes = 'textarea[aria-label="讲者备注"]';
  await until(() => evaluate(ui(notes) + '?.value.includes("Leave the completed control sheet at the desk.")'),
    'locate the native speaker note on the selected fifth slide');
  await activate(thumb(6), 'choose the final native note by its slide');
  await rendered(reader, 6);
  await until(() => evaluate(ui(notes) + '?.value.includes("DISPATCH REVIEW END")'), 'render the final slide’s own speaker note');
  assert.equal(await evaluate(ui(notes) + '.readOnly'), true);
  assert.equal((await status()).dirty, false);

  await edit();
  await rendered(footer, 6);
  assert.equal(await evaluate(ui(footer + ' .pdf-total') + '.textContent.trim()'), '/ 6');
  await activate(button(footer, '上一页'), 'navigate through the bottom status bar');
  await rendered(footer, 5);
  await shot('checklist-pptx-viewing-editor-page-status');
  await activate(button(footer, '连续查看'), 'choose continuous mode from the bottom status bar');
  await rendered(footer, 5);
  assert.deepEqual(await visible(viewport + ' .slide-surface[data-document-page]'), continuous);
  await activate(button(footer, '单页查看'), 'choose single mode from the bottom status bar');
  await rendered(footer, 5);
  assert.deepEqual(await mounted(), [5]);
  const titleObject = page(5) + ' [data-slide-shape=' + JSON.stringify(source.slides[4].elements.find(item => item.text === titles[4]).id) + ']';
  await activate(titleObject, 'select the authored object before leaving the active page');
  await wait(titleObject + '.office-active-object', 'focus the object on the mounted slide');
  await jump(footer, 4);
  assert.deepEqual(await mounted(), [4]);
  assert.equal(await evaluate(`Boolean(${ui(page(4) + ' .office-active-object')})`), false);
  await jump(footer, 5);
  assert.deepEqual(await mounted(), [5]);
  await wait(titleObject + '.office-active-object', 'restore the still-visible native object selected on the original slide');

  const fit = async (name, axis) => {
    await activate(button(footer, name), 'measure the native slide using ' + name);
    const target = ui(page(5));
    return until(async () => {
      const sizes = await evaluate(`(() => {
        const view = ${ui(viewport)};
        const style = getComputedStyle(view);
        const paper = ${target};
        const rect = paper.getBoundingClientRect();
        const workspace = paper.closest('.office-slide-workspace');
        const padding = workspace && getComputedStyle(workspace);
        return { canvasWidth: rect.width, canvasHeight: rect.height,
          availableWidth: view.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight)
            - (padding ? parseFloat(padding.paddingLeft) + parseFloat(padding.paddingRight) : 0),
          availableHeight: view.clientHeight - parseFloat(style.paddingTop) - parseFloat(style.paddingBottom)
            - (padding ? parseFloat(padding.paddingTop) + parseFloat(padding.paddingBottom) : 0),
          ratioLabel: ${ui(zoomField(footer))}.value };
      })()`);
      const widthFit = Math.abs(sizes.canvasWidth - sizes.availableWidth) <= 2;
      const heightFit = Math.abs(sizes.canvasHeight - sizes.availableHeight) <= 2;
      if (axis === 'width') return widthFit ? sizes : undefined;
      return (widthFit || heightFit) && sizes.canvasWidth <= sizes.availableWidth + 2
        && sizes.canvasHeight <= sizes.availableHeight + 2 ? sizes : undefined;
    }, 'match the actual available canvas for ' + name);
  };
  await resize(1530, 690);
  await activate(button(footer, '原始大小'), 'show the file at its native 100 percent dimensions');
  const actual = await until(() => evaluate(`(() => {
    const slide = ${ui(page(5))}.getBoundingClientRect();
    if (${ui(zoomField(footer))}.value !== "100%") return undefined;
    return { width: slide.width, height: slide.height };
  })()`), 'read the 100 percent scale and document dimensions');
  assert.ok(Math.abs(actual.width - source.slideSize.width / 9525) < 1, JSON.stringify(actual));
  assert.ok(Math.abs(actual.height - source.slideSize.height / 9525) < 1, JSON.stringify(actual));
  const width = await fit('适应宽度', 'width');
  const pageFit = await fit('适应整页', 'page');
  assert.ok(width.canvasHeight > pageFit.canvasHeight + 45);
  await rendered(footer, 5);
  await shot('checklist-pptx-viewing-editor-fit-entire-page');

  const zoom = async value => {
    const target = ui(zoomField(footer));
    await evaluate(target + '.focus();' + target + '.select()');
    await call('Input.insertText', { text: value + '%' });
    await press('Enter', 'Enter', 13);
    await until(() => evaluate(target + '.value === ' + JSON.stringify(value + '%')), 'apply numeric zoom ' + value);
  };
  const anchor = () => evaluate(`(() => {
    const view = ${ui(viewport)};
    const box = view.getBoundingClientRect();
    const slide = ${ui(page(5))}.getBoundingClientRect();
    return { x: (box.left + view.clientWidth / 2 - slide.left) / slide.width,
      y: (box.top + view.clientHeight / 2 - slide.top) / slide.height, width: slide.width };
  })()`);
  await zoom(180);
  await evaluate(`(() => {
    const view = ${ui(viewport)};
    view.scrollLeft = (view.scrollWidth - view.clientWidth) * .57;
    view.scrollTop = (view.scrollHeight - view.clientHeight) * .41;
  })()`);
  const anchorBefore = await anchor();
  await zoom(240);
  const anchorAfter = await anchor();
  assert.ok(Math.abs(anchorAfter.width / anchorBefore.width - 240 / 180) < .002);
  assert.ok(Math.abs(anchorBefore.x - anchorAfter.x) < .01 && Math.abs(anchorBefore.y - anchorAfter.y) < .01,
    JSON.stringify({ anchorBefore, anchorAfter }));
  await rendered(footer, 5);

  await resize(1530, 930);
  await openSorter();
  const card = index => grid + '[data-sorter-slide=' + JSON.stringify(source.slides[index].id) + ']';
  const hidden = card(3) + '[data-hidden-slide="true"] small';
  assert.equal(await evaluate(ui(hidden) + '.innerText'), '已隐藏');
  await evaluate(`(() => {
    const grid = document.querySelector(${JSON.stringify(sorter + ' [role=listbox]')});
    window.pptxSlideGridInput = [];
    grid.addEventListener('click', event => {
      const option = event.target.closest('[data-sorter-slide]');
      if (option) window.pptxSlideGridInput.push({ id: option.dataset.sorterSlide,
        trusted: event.isTrusted, shift: event.shiftKey, meta: event.metaKey });
    }, {capture:true});
  })()`);
  const clickCard = async (index, modifiers = 0) => {
    await evaluate(ui(card(index)) + '.scrollIntoView({block:"nearest"})');
    const at = await mousePoint(card(index));
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1, modifiers });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount: 1, modifiers });
  };
  const selected = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(grid + '[aria-selected=true]')}),
    card => card.dataset.sorterSlide)`);
  await clickCard(1);
  await clickCard(4, 8);
  assert.deepEqual(await selected(), ['257', '258', '259', '260']);
  await clickCard(2, 4);
  await clickCard(3, 4);
  const selectedIds = await selected();
  assert.deepEqual(selectedIds, ['257', '260']);
  const gridClicks = await evaluate('window.pptxSlideGridInput');
  assert.deepEqual(gridClicks, [
    { id: '257', trusted: true, shift: false, meta: false },
    { id: '260', trusted: true, shift: true, meta: false },
    { id: '258', trusted: true, shift: false, meta: true },
    { id: '259', trusted: true, shift: false, meta: true },
  ]);
  assert.equal(await evaluate(ui(sorter + ' [role=status]') + '.innerText'), '已选择 2 页');
  await shot('checklist-pptx-viewing-trusted-grid-multiselection');
  await activate(button(sorter, '隐藏所选'), 'commit one native operation for the selected two slides');
  const expectedHidden = [false, true, false, true, true, false];
  await until(async () => JSON.stringify((await presentation()).slides.map(slide => slide.hidden)) === JSON.stringify(expectedHidden),
    'verify precisely the selected ids become hidden in the active AST');
  assert.deepEqual(readFileSync(file), original);
  await activate(button(sorter, '关闭'), 'return to the editor after applying the grid selection');
  await saveDocument();
  const saved = readFileSync(file);
  const sourceParts = unzipSync(original), savedParts = unzipSync(saved);
  assert.deepEqual(Object.keys(savedParts).sort(), Object.keys(sourceParts).sort());
  const changedParts = Object.keys(savedParts).filter(part => !Buffer.from(savedParts[part]).equals(sourceParts[part])).sort();
  assert.deepEqual(changedParts, ['ppt/slides/slide2.xml', 'ppt/slides/slide5.xml']);

  await reopenSavedOffice(fixture, page(1));
  assert.deepEqual((await presentation()).slides.map(slide => slide.hidden), expectedHidden);
  await edit();
  await rendered(footer, 1);
  assert.deepEqual(await mounted(), [1]);
  await shot('checklist-pptx-single-canvas-cold-reopen');
  passed('PPTX-R002');
  await openSorter();
  const reopenedHidden = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(grid + '[data-hidden-slide=true]')}),
    card => card.dataset.sorterSlide)`);
  assert.deepEqual(reopenedHidden, ['257', '259', '260']);
  await shot('checklist-pptx-viewing-grid-reopened-native-marks');
  await evaluate(ui(card(2)) + '.scrollIntoView({block:"nearest"})');
  const jumpToCard = await mousePoint(card(2));
  for (const clickCount of [1,2]) {
    await call('Input.dispatchMouseEvent', { type:'mousePressed',...jumpToCard,button:'left',buttons:1,clickCount });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased',...jumpToCard,button:'left',clickCount });
  }
  await until(()=>evaluate('!'+ui(sorter)),'double click leaves the grid');
  await rendered(footer,3);
  assert.deepEqual(await mounted(), [3]);
  assert.equal(await evaluate(ui(thumb(3))+'.getAttribute("aria-current")'),'page');
  passed('U-J01 U-J02 selected slide survives return to normal view');
  await activate('.document-mode[aria-label="只读"]', 'open the saved deck as a reader');
  await wait(pageField(reader), 'show reader page controls after reopening');
  await jump(reader, 5);
  // Device emulation keeps the same viewport while the native window is changing size.
  const visibleWindow = process.env.MOKREW_TEST_DESKTOP_VISIBLE === '1';
  const painted = () => evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  if (visibleWindow) await call('Emulation.clearDeviceMetricsOverride');
  await painted();
  const bounds = () => evaluate('({width:innerWidth,height:innerHeight,screen:screen.width,focus:document.hasFocus()})');
  const before = await bounds();
  await activate(button(reader, '全屏阅读'), 'enter full-screen for the actual reopened presentation');
  await until(() => evaluate('document.fullscreenElement?.matches(".document-pane")'),
    'display the reader as a true browser fullscreen element');
  const full = visibleWindow && await until(async () => {
    const size = await bounds();
    return size.focus && size.width >= size.screen - 1 && size;
  }, 'wait for the native reader to occupy the display');
  await painted();
  await activate(button(reader, '下一页'), 'navigate from the fifth slide inside fullscreen');
  await rendered(reader, 6);
  await shot('checklist-pptx-viewing-reopened-fullscreen');
  await activate(button(reader, '退出全屏阅读'), 'exit the fullscreen presentation');
  await until(() => evaluate('!document.fullscreenElement'), 'leave browser fullscreen');
  const restored = visibleWindow && await until(async () => {
    const size = await bounds();
    return size.focus && size.width === before.width && size.height === before.height && size;
  }, 'restore the original native viewport before dragging a divider');
  console.log('Fullscreen viewports', JSON.stringify({before,full,restored}));
  await painted();
  if (visibleWindow) await resize(1530,930);
  await painted();
  await rendered(reader, 6);

  await toggleMax(false);
  const {before:dockWidthBefore,after:dockWidthAfter} = await resizeEditorDock(context, width => width-86);
  assert.ok(dockWidthBefore - dockWidthAfter > 50);
  await rendered(reader, 6);
  assert.equal((await status()).dirty, false);
  assert.deepEqual(readFileSync(file), saved);
  await shot('checklist-pptx-viewing-dock-resize-page-preserved');
  const scrollPoint = await mousePoint(viewport);
  await call('Input.dispatchMouseEvent', { type:'mouseWheel', ...scrollPoint, deltaY:-9999, deltaX:0 });
  await rendered(reader,1);
  await jump(reader,6);
  await rendered(reader,6);
  assert.equal((await status()).dirty,false);

  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  for (const bytes of [original, saved]) {
    const document = createPptxDocumentSession(file, bytes);
    try { assert.equal((await document.validateSchema({})).invalidParts, 0); }
    finally { document.close(); }
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-40-slide-grid-visibility-reopened.pptx'), saved);
    writeFileSync(join(savedChecklistSamples, 'slide-viewing-proof.json'), JSON.stringify({
      continuous, selectedAfterMode, statusTotal: 6, actual, width, pageFit, gridClicks, selectedIds, changedParts,
      reopenedHidden, fullscreenSlide: 6, anchorBefore, anchorAfter, dockWidthBefore, dockWidthAfter,
    }, null, 2) + '\n');
  }
  passed('PPTX-E040', 'PPTX-E041', 'PPTX-E042', 'PPTX-E043', 'PPTX-E044', 'PPTX-R001', 'PPTX-R003',
    'PPTX-R004', 'PPTX-R006', 'PPTX-R008', 'PPTX-R009', 'PPTX-R010', 'PPTX-R011', 'PPTX-R012', 'PPTX-R013',
    'PPTX-R014', 'PPTX-R015');
}
