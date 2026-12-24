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
import { copyFileSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';
import { commitSlideText, selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';

const fixture = 'pptx-17-master-layout-design.pptx';
const video = 'pptx-55-replacement-local.webm';
const picture = 'pptx-55-replacement-poster.png';
const audio = 'pptx-53-harbor-cue.wav';
export const pptxContentPlaceholderFixtures = [fixture, video, picture, audio];

const paper = '.document-body .slide-surface';
const page = index => paper + `[data-document-page="${index}"]:not([hidden])`;
const slot = (slide, id) => page(slide.number) + ` [data-slide-shape="${id}"]`;
const command = caption => `button[aria-label=${JSON.stringify(caption)}]:not(:disabled)`;
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const popup = '.form-popover form';
const picker = '.path-picker[open]';

export async function checkPptxContentPlaceholderDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, waitForForm } = context;
  const original = unzipSync(readFileSync(join(project, fixture)));
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' }))
    .content.presentation;
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const exists = selector => evaluate(`Boolean(${ui(selector)})`);
  const tab = caption => hit(caption, `.document-ribbon [role=tab][aria-label=${JSON.stringify(caption)}]`);
  const ribbon = caption => hit(caption, '.document-ribbon ' + command(caption));
  const history = caption => hit(caption, '.office-quick-actions ' + command(caption));
  const key = async (key, windowsVirtualKeyCode, modifiers = 0) => {
    const code = key.length === 1 ? 'Key' + key.toUpperCase() : key;
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code, windowsVirtualKeyCode, modifiers });
  };
  const clickAt = async (selector, left, top) => {
    const point = await evaluate(`(() => {
      const owner = ${ui(selector)};
      const box = owner.getBoundingClientRect();
      const x = box.left + box.width * ${left}, y = box.top + box.height * ${top};
      if (!owner.contains(document.elementFromPoint(x, y))) throw new Error('Canvas point is obscured');
      return { x, y };
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
  };
  const focus = selector => until(() => evaluate(`document.activeElement === ${ui(selector)}`), `focus ${selector}`);
  const ready = async slide => {
    const revision = String((await state()).revision);
    await until(() => evaluate(`${ui(page(slide.number))}?.dataset.documentRevision === ${JSON.stringify(revision)}`), 'render the current native slide revision');
  };
  const edit = async () => {
    await hit('enter edit mode', '.document-mode[aria-label="编辑"]');
    await until(() => exists('.document-mode[aria-label="只读"]:not([aria-busy])'), 'enter native slide editing');
  };
  const navigate = async slide => {
    const number = (await read()).slides.findIndex(item => item.id === slide.id) + 1;
    assert.ok(number > 0, 'the intended slide still exists');
    const row = `.office-nav [data-slide-number="${number}"]`;
    await hit('activate slide ' + number, row);
    await until(() => exists(row + '[aria-current="page"]'), 'select the intended slide thumbnail');
    await ready({ ...slide, number });
    await until(() => evaluate(`${ui(page(number))}?.dataset.slideId === ${JSON.stringify(slide.id)}`), 'display the intended native slide');
    return number;
  };
  const addSlide = async (layout, kind = 'obj') => {
    const count = (await read()).slides.length;
    await tab('开始');
    await ribbon('新建幻灯片选项');
    await hit('choose native layout ' + layout, `.office-slide-layout-picker [data-layout-part=${JSON.stringify(layout)}]`);
    const slide = await until(async () => {
      const slides = (await read()).slides;
      if (slides.length !== count + 1) return;
      const number = await evaluate(`Number(${ui('.office-nav [data-slide-number][aria-current="page"]')}?.dataset.slideNumber)`);
      return slides[number - 1]?.layout.partPath === layout && { ...slides[number - 1], number };
    }, 'create and select a real slide with the chosen layout');
    const slots = slide.elements.filter(shape => shape.placeholder?.type === kind);
    assert.ok(slots.length, JSON.stringify({ layout, elements: slide.elements }));
    for (const source of slots) {
      assert.equal(source.placeholderSources.layout.partPath, layout);
      assert.equal(source.text, '');
      await until(() => exists(slot(slide, source.id) + ' .office-slide-content-actions'), 'display the new content placeholder actions');
    }
    await ready(slide);
    return { slide, slots };
  };
  const getShape = async (slide, id) => (await read()).slides.find(item => item.id === slide.id)?.elements.find(shape => shape.id === id);
  const getKind = (slide, source, type) => until(async () => {
    const node = await getShape(slide, source.id);
    return node?.type === type && node;
  }, `read the original placeholder ${source.id} as ${type}`);
  const sameSlot = (placed, source) => {
    assert.equal(placed.id, source.id);
    assert.deepEqual(placed.placeholder, source.placeholder);
    assert.deepEqual(placed.placeholderSources.layout, source.placeholderSources.layout);
    assert.deepEqual(placed.bounds, source.bounds);
  };
  const icon = (slide, source, kind) => slot(slide, source.id) + ` button[data-slide-placeholder-insert="${kind}"]`;
  const insertFile = async (slide, source, kind, filename) => {
    await mouseClick(icon(slide, source, kind));
    await hit('choose local ' + filename, picker + ` .path-picker-row[data-path=${JSON.stringify(join(project, filename))}]`);
    await hit('confirm the local resource', picker + ' .path-picker-accept:not(:disabled)');
    await until(async () => !await exists(picker), 'close the chosen resource picker');
  };
  const undoReplace = async (slide, source, type) => {
    await history('撤销');
    sameSlot(await getKind(slide, source, 'shape'), source);
    await ready(slide);
    await until(() => exists(slot(slide, source.id) + ' .office-slide-content-actions'), 'restore the insertion entry points on undo');
    await history('重做');
    sameSlot(await getKind(slide, source, type), source);
    await ready(slide);
    assert.equal(await exists(slot(slide, source.id) + ' .office-slide-content-actions'), false);
  };
  const playSlide = async slide => {
    const number = await navigate(slide);
    await tab('放映');
    await mouseClick('.document-ribbon ' + command('从当前页放映'));
    try {
      await until(() => evaluate(`${ui(stage)}?.dataset.slideId === ${JSON.stringify(slide.id)}`), 'paint actual slideshow page ' + slide.id);
    } catch (error) {
      await shot('unavailable-slideshow-' + slide.id);
      const visible = await evaluate(`({ stage: ${ui(stage)}?.dataset.slideId, editor: ${ui(page(number))}?.dataset.slideId,
        notice: ${ui('#notice')}?.textContent, show: Boolean(${ui('.office-slideshow[open]')}) })`);
      throw new Error(JSON.stringify(visible), { cause: error });
    }
    assert.equal(await exists(stage + ' :is([data-slide-empty-text], .office-slide-content-actions)'), false);
  };
  const closeShow = () => hit('close the running slideshow', '.office-slideshow[open] ' + command('关闭'));

  await resize(1536, 944);
  await openOffice(fixture, page(1));
  await edit();
  const layout = 'ppt/slideLayouts/slideLayout2.xml';
  const { slide: tableSlide, slots: [tableSlot] } = await addSlide(layout);
  const tableShape = slot(tableSlide, tableSlot.id);
  const textBox = tableShape + ' > .slide-text-box';
  const empty = await state();
  assert.equal(await evaluate(`${ui(tableShape)}.getAttribute('aria-label')`), tableSlot.name);
  assert.equal(await evaluate(`Array.from(${ui(tableShape)}.querySelectorAll('button[data-slide-placeholder-insert]'),
    button => button.dataset.slidePlaceholderInsert).join(',')`), 'table,chart,diagram,picture,video,audio');
  await shot('pptx-083-content-placeholder-entries');
  const colors = () => evaluate(`({ button: getComputedStyle(${ui(icon(tableSlide, tableSlot, 'table'))}).backgroundColor,
    ink: getComputedStyle(${ui(icon(tableSlide, tableSlot, 'table'))}).color, paper: getComputedStyle(${ui(page(tableSlide.number))}).backgroundColor })`);
  const beforeTheme = await colors();
  await hit('open account controls', '#activity [data-rail-view="account"]');
  await hit('open settings', '.management-home ' + command('设置'));
  await hit('choose the appearance settings', '.settings-tabs ' + command('常规'));
  await hit('select the light theme', '.theme-options ' + command('浅色'));
  await hit('apply the light theme', '.management-footer .primary-button');
  await until(() => evaluate(`document.documentElement.dataset.theme === 'light'`), 'apply the light Mokrew theme');
  await hit('return to the editor', '.management-header ' + command('关闭管理中心'));
  await ready(tableSlide);
  await until(async () => {
    const current = await colors();
    return current.button !== beforeTheme.button && current.ink !== beforeTheme.ink;
  }, 'paint the content placeholder controls in the light theme');
  const afterTheme = await colors();
  assert.notEqual(beforeTheme.button, afterTheme.button);
  assert.notEqual(beforeTheme.ink, afterTheme.ink);
  assert.equal(beforeTheme.paper, afterTheme.paper);
  await shot('pptx-083-light-content-placeholder-entries');
  const thumbnails = `.office-nav [data-slide-number="${tableSlide.number}"] .slide-surface`;
  await until(() => exists(thumbnails), 'draw the real thumbnail for the empty slide');
  assert.equal(await exists(thumbnails + ' :is([data-slide-empty-text], .office-slide-content-actions)'), false);
  await playSlide(tableSlide);
  await shot('pptx-083-empty-content-on-stage');
  await closeShow();
  assert.equal((await state()).revision, empty.revision);
  if (savedChecklistSamples) {
    const output = join(savedChecklistSamples, 'empty-slide-raster');
    mkdirSync(output, { recursive: true });
    await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: output });
    try {
      await tab('工具');
      await ribbon('导出当前幻灯片图像');
      const raster = await until(() => {
        const file = readdirSync(output).find(name => name.endsWith('.png'));
        return file && loadImage(readFileSync(join(output, file)));
      }, 'download the image of the real empty slide');
      const canvas = createCanvas(raster.width, raster.height);
      const graphics = canvas.getContext('2d');
      graphics.drawImage(raster, 0, 0);
      const { x, y, width, height } = tableSlot.bounds;
      const deck = await read();
      const scaleX = raster.width / deck.slideSize.width, scaleY = raster.height / deck.slideSize.height;
      const rasterBounds = [Math.ceil(x * scaleX), Math.ceil(y * scaleY), Math.floor(width * scaleX) - 2, Math.floor(height * scaleY) - 2];
      const pixels = graphics.getImageData(...rasterBounds).data;
      assert.ok(pixels.every((channel, index) => channel === pixels[index % 4]), 'the exported blank content region contains no prompt or insertion icons');
    } finally {
      await call('Page.setDownloadBehavior', { behavior: 'default' });
    }
  }
  await clickAt(textBox, .12, .14);
  await focus(textBox + slideTextEditor);
  assert.equal(await evaluate('window.getSelection().isCollapsed'), true);
  await key('Escape', 27);
  await clickAt(tableShape, .30, 0);
  await focus(tableShape);
  assert.equal(await exists(textBox + slideTextEditor), false);
  await key('Enter', 13);
  await focus(textBox + slideTextEditor);
  await key('Escape', 27);
  await focus(tableShape);
  await key('D', 68);
  await focus(textBox + slideTextEditor);
  assert.equal(await evaluate(`${ui(textBox + slideTextEditor + ' [data-slide-text-offset="0"]')}.textContent`), 'D');
  await call('Input.insertText', { text: 'raft' });
  await commitSlideText(context);
  await until(async () => (await getShape(tableSlide, tableSlot.id)).text === 'Draft', 'keep the typed text on the original placeholder');
  await ready(tableSlide);
  assert.equal(await exists(icon(tableSlide, tableSlot, 'table')), false);
  await clickAt(tableShape, .30, 0);
  await key('Enter', 13);
  await focus(textBox + slideTextEditor);
  await evaluate(selectSlideText(ui(textBox + slideTextEditor), 0, 5));
  await key('Backspace', 8);
  await commitSlideText(context);
  await until(async () => (await getShape(tableSlide, tableSlot.id)).text === '', 'clear the native draft and restore the placeholder');
  await ready(tableSlide);

  const tableIcon = icon(tableSlide, tableSlot, 'table');
  const tablePicker = '.office-slide-table-picker';
  const beforeTable = await state();
  await mouseClick(tableIcon);
  await until(() => exists(tablePicker), 'the canvas table icon opens the row and column grid');
  await key('Escape', 27);
  await until(async () => !await exists(tablePicker), 'cancel the table size grid');
  await focus(tableIcon);
  assert.equal((await state()).revision, beforeTable.revision);
  assert.equal((await state()).cursor, beforeTable.cursor);
  await tab('插入');
  await ribbon('表格');
  await mouseClick(tablePicker + ' [data-rows="2"][data-columns="3"]');
  const table = await getKind(tableSlide, tableSlot, 'table');
  sameSlot(table, tableSlot);
  assert.deepEqual([table.rows.length, table.columns.length], [2, 3]);
  assert.equal((await state()).cursor, beforeTable.cursor + 1);
  const editor = (r, c) => tableShape + ` [data-slide-cell="${table.id}:cell:${r}:${c}"]` + slideTextEditor;
  const cellText = async (r, c) => (await getShape(tableSlide, table.id))?.rows?.[r]?.cells?.[c]?.text;
  await focus(editor(0, 0));
  await call('Input.imeSetComposition', { text: '交接', selectionStart: 2, selectionEnd: 2 });
  await until(() => evaluate(`${ui(editor(0, 0))}?.textContent === '交接'`), 'show provisional text at the first cell caret');
  assert.equal(await cellText(0, 0), '');
  await shot('pptx-114-placeholder-table-first-cell');
  await call('Input.insertText', { text: '交接' });
  await key('Tab', 9);
  await focus(editor(0, 1));
  assert.equal(await cellText(0, 0), '交接');
  await call('Input.insertText', { text: 'Night shift' });
  await key('Tab', 9);
  await focus(editor(0, 2));
  await key('Tab', 9);
  await focus(editor(1, 0));
  await key('Tab', 9, 8);
  await focus(editor(0, 2));
  await key('Escape', 27);
  for (const column of [1, 0]) {
    await history('撤销');
    await until(async () => await cellText(0, column) === '', 'undo one cell entry');
  }
  await undoReplace(tableSlide, tableSlot, 'table');
  for (const [column, word] of ['交接', 'Night shift'].entries()) {
    await history('重做');
    await until(async () => await cellText(0, column) === word, 'redo the native cell entry');
  }
  passed('PPTX-114 placeholder table targeting, composition, Tab and undo');

  const { slide: mediaSlide, slots: [chartSlot, videoSlot] } = await addSlide('ppt/slideLayouts/slideLayout4.xml');
  await mouseClick(icon(mediaSlide, chartSlot, 'chart'));
  await until(() => exists(popup + ' input[aria-label="标题"]'), 'open the chart form from its canvas icon');
  await evaluate(`${ui(popup + ' input[aria-label="标题"]')}.focus()`);
  await call('Input.insertText', { text: 'Shift count' });
  await evaluate(`${ui(popup)}.requestSubmit()`);
  await waitForForm();
  const chart = await getKind(mediaSlide, chartSlot, 'chart');
  sameSlot(chart, chartSlot);
  assert.equal(chart.title, 'Shift count');
  await undoReplace(mediaSlide, chartSlot, 'chart');
  await insertFile(mediaSlide, videoSlot, 'video', video);
  sameSlot(await getKind(mediaSlide, videoSlot, 'video'), videoSlot);
  await undoReplace(mediaSlide, videoSlot, 'video');

  const { slide: imageSlide, slots: [imageSlot] } = await addSlide('ppt/slideLayouts/slideLayout9.xml', 'pic');
  assert.equal(await exists(icon(imageSlide, imageSlot, 'table')), false);
  await insertFile(imageSlide, imageSlot, 'picture', picture);
  sameSlot(await getKind(imageSlide, imageSlot, 'image'), imageSlot);
  await undoReplace(imageSlide, imageSlot, 'image');
  const { slide: audioSlide, slots: [audioSlot] } = await addSlide(layout);
  await insertFile(audioSlide, audioSlot, 'audio', audio);
  sameSlot(await getKind(audioSlide, audioSlot, 'audio'), audioSlot);
  await undoReplace(audioSlide, audioSlot, 'audio');
  await saveDocument();

  const archive = unzipSync(readFileSync(join(project, fixture)));
  for (const [name, bytes] of Object.entries(original)) {
    if (/^ppt\/slide(?:Layouts|Masters)\//u.test(name)) assert.deepEqual(archive[name], bytes, name);
  }
  await reopenSavedOffice(fixture, page(1));
  const saved = [];
  for (const [slide, source, type] of [[tableSlide, tableSlot, 'table'], [mediaSlide, chartSlot, 'chart'],
    [mediaSlide, videoSlot, 'video'], [imageSlide, imageSlot, 'image'], [audioSlide, audioSlot, 'audio']]) {
    const node = await getKind(slide, source, type);
    sameSlot(node, source);
    const pagePart = (await read()).slides.find(item => item.id === slide.id);
    const xml = Buffer.from(archive[pagePart.partPath]).toString('utf8');
    const markupTag = type === 'chart' || type === 'table' ? 'graphicFrame' : 'pic';
    const markup = [...xml.matchAll(new RegExp(`<p:${markupTag}\\b[\\s\\S]*?<\\/p:${markupTag}>`, 'gu'))]
      .map(match => match[0]).find(value => value.includes(`id="${source.id}"`));
    assert.match(markup, new RegExp(`<p:ph\\b[^>]*idx="${source.placeholder.index}"`, 'u'));
    assert.equal(pagePart.master.partPath, slide.master.partPath);
    saved.push({ type, slide: pagePart.partPath, id: source.id, layout: node.placeholderSources.layout, bounds: node.bounds });
  }
  assert.equal(await cellText(0, 0), '交接');
  assert.equal(await cellText(0, 1), 'Night shift');
  await edit();
  await playSlide(tableSlide);
  assert.match(await evaluate(`${ui(stage)}.textContent`), /交接.*Night shift/u);
  await shot('pptx-114-saved-placeholder-table-in-show');
  await closeShow();
  await playSlide(mediaSlide);
  assert.equal(await evaluate(`${ui(stage + ' .office-chart')}?.getAttribute('aria-label')`), 'Shift count');
  await mouseClick(stage + ` [data-presentation-shape="${videoSlot.id}"] ${command('播放媒体')}`);
  await until(() => evaluate(`${ui(stage + ' video')}?.currentTime > .03`), 'play content-placeholder video in the actual show');
  await shot('pptx-083-saved-chart-and-video-in-show');
  await closeShow();
  await playSlide(imageSlide);
  await until(() => evaluate(`${ui(stage + ' [data-presentation-shape="' + imageSlot.id + '"] img')}?.naturalWidth > 0`), 'decode the saved placeholder picture in the show');
  await closeShow();
  await playSlide(audioSlide);
  await mouseClick(stage + ' ' + command('播放媒体'));
  await until(() => evaluate(`${ui(stage + ' audio')}?.currentTime > .03`), 'play the saved placeholder audio in the actual show');
  await closeShow();
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples, 'placeholder-proof.json'), JSON.stringify(saved, null, 2));
    copyFileSync(join(project, fixture), join(savedChecklistSamples, 'content-placeholders-reopened.pptx'));
  }
  passed('PPTX-078 placeholder border, text and icon input routes', 'PPTX-083 template-linked content, thumbnails, export, and slideshow');

  const activeTablePage = { ...tableSlide, number: await navigate(tableSlide) };
  await tab('插入');
  await ribbon('文本框');
  await clickAt(page(activeTablePage.number), .68, .83);
  const independentText = 'Independent handover note';
  await focus(page(activeTablePage.number) + ' .office-active-object ' + slideTextEditor);
  await call('Input.insertText', { text: independentText });
  await commitSlideText(context);
  const currentTablePage = async () => (await read()).slides.find(slide => slide.id === tableSlide.id);
  const independent = await until(async () => (await currentTablePage()).elements.find(shape => shape.text === independentText),
    'write an independent native text box');
  assert.equal(independent.placeholder, undefined);
  await ready(activeTablePage);
  const changedLayout = 'ppt/slideLayouts/slideLayout8.xml';
  const destination = (await read()).layouts.find(layout => layout.partPath === changedLayout);
  const expectedBounds = destination.elements.find(shape => shape.placeholder?.index === tableSlot.placeholder.index).bounds;

  await tab('开始');
  await ribbon('版式');
  await hit('switch to Content with Caption', `.office-slide-layout-picker [data-layout-part=${JSON.stringify(changedLayout)}]`);
  await until(async () => (await currentTablePage()).layout.partPath === changedLayout, 'change the native layout for the filled slide');
  await ready(activeTablePage);
  const captionIndex = 2;
  const newCaption = (await currentTablePage()).elements.find(shape => shape.placeholder?.index === captionIndex);
  assert.equal(newCaption.placeholder.type, 'body');
  assert.equal(newCaption.placeholderSources.layout.partPath, changedLayout);
  const preserved = await getShape(tableSlide, tableSlot.id);
  assert.equal(preserved.placeholderSources.layout.partPath, changedLayout);
  assert.deepEqual(preserved.bounds, tableSlot.bounds);

  await ribbon('重置占位符位置');
  const reset = await until(async () => {
    const shape = await getShape(tableSlide, tableSlot.id);
    return shape.bounds.x === expectedBounds.x && shape.bounds.width === expectedBounds.width && shape;
  }, 'reset the filled table to the new layout bounds');
  assert.deepEqual(reset.bounds, expectedBounds);
  assert.deepEqual((await getShape(tableSlide, independent.id)).bounds, independent.bounds);
  assert.equal(await cellText(0, 0), '交接');
  const afterReset = await state();
  await history('撤销');
  await until(async () => (await getShape(tableSlide, tableSlot.id)).bounds.width === tableSlot.bounds.width, 'undo the layout position reset');
  await history('撤销');
  await until(async () => (await currentTablePage()).layout.partPath === layout, 'undo the layout and its new blank caption');
  assert.equal(await getShape(tableSlide, newCaption.id), undefined);
  await history('重做');
  await until(async () => (await currentTablePage()).layout.partPath === changedLayout, 'redo the layout and caption');
  assert.equal((await getShape(tableSlide, newCaption.id)).placeholder.index, captionIndex);
  await history('重做');
  await until(async () => (await getShape(tableSlide, tableSlot.id)).bounds.width === expectedBounds.width, 'redo the filled table position');
  assert.equal((await state()).cursor, afterReset.cursor);
  await ready(activeTablePage);
  await shot('pptx-084-reset-filled-placeholder-and-independent-text');

  await saveDocument();
  await reopenSavedOffice(fixture, page(1));
  assert.equal((await currentTablePage()).layout.partPath, changedLayout);
  const reopened = await getShape(tableSlide, tableSlot.id);
  assert.equal(reopened.placeholderSources.layout.partPath, changedLayout);
  assert.deepEqual(reopened.bounds, expectedBounds);
  assert.equal((await getShape(tableSlide, newCaption.id)).placeholderSources.layout.partPath, changedLayout);
  assert.deepEqual((await getShape(tableSlide, independent.id)).bounds, independent.bounds);
  assert.equal((await getShape(tableSlide, independent.id)).text, independentText);
  assert.equal(await cellText(0, 1), 'Night shift');
  await edit();
  await playSlide(tableSlide);
  assert.match(await evaluate(`${ui(stage)}.textContent`), /交接.*Night shift.*Independent handover note/u);
  await shot('pptx-084-reset-filled-placeholder-in-show');
  await closeShow();
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples, 'placeholder-layout-reset.json'), JSON.stringify({
      slideId: tableSlide.id, layoutBefore: layout, layoutAfter: changedLayout,
      table: { id: tableSlot.id, before: tableSlot.bounds, after: reopened.bounds },
      caption: { id: newCaption.id, source: newCaption.placeholderSources.layout },
      independent: { id: independent.id, bounds: independent.bounds },
    }, null, 2));
    copyFileSync(join(project, fixture), join(savedChecklistSamples, 'content-layout-reset-reopened.pptx'));
  }
  passed('PPTX-084 layout change and reset, native content, and independent text');
  await toggleMax(false);
}
