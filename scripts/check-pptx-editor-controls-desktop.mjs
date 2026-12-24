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
import { unzipSync } from 'fflate';

const file = 'pptx-06-embedded-pictures-and-links.pptx';
const originalTitle = 'Embedded artwork and links';
const overflowTitle = 'Embedded artwork and dispatch links';
const editedTitle = 'Embedded artwork and navigable links';
const approvedTitle = editedTitle + ' 复核通过';
const detailTitle = 'Picture size and selection';
const page = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const home = ribbon + ' [role=tab][aria-label="开始"]';
const view = ribbon + ' [role=tab][aria-label="视图"]';
const command = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const openProperties = command('属性窗格');
const pictureTab = ribbon + ' [role=tab][aria-label="图片工具"]';
const imageTools = command('下载图片源文件');
const properties = '.office-properties:not([hidden])';
const resizePane = '.office-pane-grip:not([hidden])';
const note = '.slide-dirty-status:not([hidden])';
const readerPicker = '.document-reading-controls:not([hidden]) select.slide-picker';
const popup = '.office-group-popup';
const shape = (index, id) => page(index) + ' [data-slide-shape=' + JSON.stringify(id) + ']';
const activate = (index, id) => shape(index, id) + '.office-active-object';
const current = index => '.office-nav [data-slide-number="' + index + '"][aria-current="page"]';
const inline = slideTextEditor;
const form = '.form-popover form';

export const pptxEditorControlFixtures = [file];

export async function checkPptxNarrowHomeDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, resize, savedChecklistSamples, shot, toggleMax,
    ui, until, valueOf } = context;
  const editor = '.document-pane[data-office-format="pptx"]';
  const active = editor + ' .document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const more = ribbon + ' button[aria-label="更多功能组"]:not([hidden])';
  const required = ['新建幻灯片', '新建幻灯片选项', '版式', '复制', '剪切', '粘贴', '字体', '字号', '加粗', '斜体', '下划线', '保存', '撤销', '重做'];
  const key = async (value, code) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', {
      type, key: value, code: value, windowsVirtualKeyCode: code,
    });
  };
  const paneWidth = () => evaluate(ui(editor) + '.getBoundingClientRect().width');
  await resize(1280, 900);
  await openOffice(file, page(1));
  await hit('enter the presentation editor', '.document-mode[aria-label="编辑"]');
  const id = await activeDocument();
  const { content } = await host.runtime.dispatch('document.preview', { id });
  const titleId = content.presentation.slides[0].elements.find(item => item.text === originalTitle)?.id;
  assert.ok(titleId);
  await hit('select the slide title for formatting', shape(1, titleId));
  await hit('open the Home ribbon', ribbon + ' [role=tab][aria-label="开始"]');
  const target = shape(1, titleId) + '.office-active-object';
  await toggleMax(false);
  const width = await until(async () => {
    const current = await paneWidth();
    return current >= 385 && current <= 450 && current;
  }, 'use an approximately 416 CSS pixel editor Dock in the 1280 pixel window');
  const unavailable = () => evaluate(`(() => {
    const header = ${ui(ribbon)};
    return ${JSON.stringify(required)}.filter(label => {
      const control = header.querySelector(label === '字体'
        ? '.office-font-family input[data-office-command="字体"]'
        : '[aria-label="' + label + '"]');
      if (!control || control.closest('[inert]') || getComputedStyle(control).visibility !== 'visible') return true;
      const outer = header.getBoundingClientRect(), bounds = control.getBoundingClientRect();
      return !bounds.width || bounds.left < outer.left - 1 || bounds.right > outer.right + 1;
    });
  })()`);
  await until(async () => !(await unavailable()).length, 'fit the common Home commands after resizing the Dock');
  assert.deepEqual(await unavailable(), [], 'keep the common Home commands visible at ' + width + ' CSS px');
  assert.equal(await evaluate('Boolean(' + ui(active) + ' && ' + ui(target) + ')'), true);
  await shot('pptx-ui-014-narrow-home');
  const viewport = editor + ' .document-body';
  const anchor = () => evaluate(`(() => {
    const body = ${ui(viewport)}, frame = body.getBoundingClientRect();
    const paper = ${ui(active)}.getBoundingClientRect();
    const cx = frame.left + body.clientLeft + body.clientWidth / 2;
    const cy = frame.top + body.clientTop + body.clientHeight / 2;
    return { x: (cx - paper.left) / paper.width, y: (cy - paper.top) / paper.height,
      width: paper.width, height: paper.height, cx, cy, left: body.scrollLeft, top: body.scrollTop,
      maxLeft: body.scrollWidth - body.clientWidth, maxTop: body.scrollHeight - body.clientHeight };
  })()`);
  await valueOf('.slide-status-tools input[data-zoom]', '180%');
  const beforePan = await until(async () => {
    const measured = await anchor();
    return measured.width > 1900 && measured;
  }, 'mount a zoomed page large enough to pan inside the narrow Dock');
  const wheel = (deltaX, deltaY) => call('Input.dispatchMouseEvent', {
    type: 'mouseWheel', x: beforePan.cx, y: beforePan.cy, deltaX, deltaY });
  await wheel(beforePan.left < beforePan.maxLeft / 2 ? 104 : -104, 0);
  await until(async () => Math.abs((await anchor()).left - beforePan.left) > 20, 'pan the zoomed slide horizontally');
  await wheel(0, beforePan.top < beforePan.maxTop / 2 ? 82 : -82);
  const scrolled = await until(async () => {
    const measured = await anchor();
    return Math.abs(measured.top - beforePan.top) > 20 && measured;
  }, 'pan the zoomed slide vertically').catch(async error => {
    throw new Error(error.message + ' · ' + JSON.stringify({ before: beforePan, after: await anchor() }), { cause: error });
  });
  const errors = {};
  const checkAnchor = label => until(async () => {
    const measured = await anchor();
    const error = { x: (measured.x - scrolled.x) * measured.width, y: (measured.y - scrolled.y) * measured.height };
    errors[label] = error;
    return Math.abs(error.x) <= 2 && Math.abs(error.y) <= 2;
  }, 'keep the scrolled slide anchor after ' + label).catch(error => {
    throw new Error(error.message + ' · ' + JSON.stringify(errors[label]), { cause: error });
  });
  await until(() => evaluate('Boolean(' + ui(more) + ')'), 'show overflow for less frequent groups');
  await evaluate(ui(more) + '.focus()');
  assert.equal(await evaluate('document.activeElement === ' + ui(more)), true);
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', {
    type, key: ' ', code: 'Space', windowsVirtualKeyCode: 32, ...(type === 'keyDown' ? { text: ' ' } : {}),
  });
  await until(() => evaluate('Boolean(' + ui('[role=menuitem][aria-label="编辑"]') + ')'), 'reach a folded group by keyboard');
  await key('Escape', 27);
  await until(() => evaluate('document.activeElement === ' + ui(more)), 'restore keyboard focus to More');
  const fold = ribbon + ' button[aria-label="折叠功能区"]';
  const expand = ribbon + ' button[aria-label="展开功能区"]';
  await evaluate(ui(fold) + '.focus()');
  await mouseClick(fold);
  await until(() => evaluate(`${ui(ribbon + ' .office-ribbon-body')}?.hidden`), 'give the same canvas more vertical room');
  assert.equal(await evaluate('Boolean(' + ui(target) + ')'), true);
  await until(() => evaluate('document.activeElement === ' + ui(expand)), 'retain the ribbon toggle focus when folded');
  await checkAnchor('folding');
  await mouseClick(expand);
  await until(async () => (await unavailable()).length === 0, 'restore the common Home commands');
  await until(() => evaluate('document.activeElement === ' + ui(fold)), 'keep the ribbon toggle focus after expansion');
  await checkAnchor('expanding');

  const splitter = await evaluate(`(() => {
    const edge = ${ui(editor)}.closest('.dock').getBoundingClientRect().left;
    for (const handle of document.querySelectorAll('.dock .handle.right')) {
      const bounds = handle.getBoundingClientRect();
      const x = bounds.left + bounds.width / 2;
      if (Math.abs(x - edge) <= 8) return { x, y: bounds.top + bounds.height / 2 };
    }
  })()`);
  assert.ok(splitter, 'find the real splitter beside the editor Dock');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...splitter, button: 'left', buttons: 1, clickCount: 1 });
  const wider = { x: splitter.x - 22, y: splitter.y };
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...wider, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...wider, button: 'left', clickCount: 1 });
  const resized = await until(async () => { const current = await paneWidth(); return current > width + 10 && current },
    'resize the editor with its actual Dock splitter');
  assert.equal(await evaluate('Boolean(' + ui(target) + ')'), true);
  await checkAnchor('dragging the divider');
  await toggleMax(true);
  await until(async () => await paneWidth() > 900, 'maximize the same editor Dock');
  assert.equal(await activeDocument(), id);
  assert.equal(await evaluate('Boolean(' + ui(target) + ')'), true);
  await checkAnchor('maximizing');
  await toggleMax(false);
  await until(async () => Math.abs(await paneWidth() - resized) <= 1, 'restore the resized editor Dock width');
  assert.equal(await activeDocument(), id);
  assert.equal(await evaluate('Boolean(' + ui(target) + ')'), true);
  await checkAnchor('restoring the Dock');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'narrow-dock-anchor-proof.json'),
    JSON.stringify({ width, resized, scrolled, errors }, null, 2) + '\n');
  passed('PPTX-UI-014 common commands, keyboard overflow and Dock restoration');
}

export async function checkPptxEditorControlsDesktop(context) {
  const { host, project, activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate, valueOf, ui, click, hit,
    toggleMax, resize, waitForForm, until, shot, readable, passed, savedChecklistSamples, call, mouseClick } = context;
  const wait = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const gone = (selector, description) => until(() => evaluate('!' + ui(selector)), description);
  const seen = (selector, text) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text);
  const read = () => host.runtime.dispatch('document.status', { id });
  const shaped = (index, phrase) => until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(page(index) + ' [data-slide-shape]')}))
    .find(item => item.textContent.trim() === ${JSON.stringify(phrase)})?.dataset.slideShape`), 'paint native shape with text ' + phrase);
  const photo = index => until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(page(index) + ' img')}))
    .find(img => img.naturalWidth > 0 && img.getBoundingClientRect().width > 0)?.closest('.slide-shape')?.dataset.slideTextObject`),
    'paint the authored slide image on page ' + index);
  const edit = () => hit('enter the native presentation editor', '.document-mode[aria-label="编辑"]');
  const tab = (label, selected = false) => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']'
    + (selected ? '[aria-selected="true"]' : '');
  const showSlide = async index => {
    await wait('.document-mode[aria-label="只读"]', 'finish switching to the native editor');
    const control = ui('.office-nav [data-slide-number="' + index + '"]');
    await until(() => evaluate(`(() => {
      const page = ${control};
      if (!page) return false;
      if (page.getAttribute('aria-current') === 'page') return true;
      page.click();
      return false;
    })()`), 'activate the native editor slide ' + index);
  };
  const select = (index, id) => hit('select drawing object ' + id + ' on page ' + index, shape(index, id));
  const focus = selector => evaluate(ui(selector) + '.focus({preventScroll:true})');
  const key = async (value, modifiers = 0) => {
    const codes = { ArrowLeft: 37, ArrowRight: 39, F2: 113, End: 35, Home: 36, Tab: 9, Escape: 27, Enter: 13, c: 67, v: 86 };
    const args = { key: value, code: value.length === 1 ? 'Key' + value.toUpperCase() : value, windowsVirtualKeyCode: codes[value], modifiers };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...args });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...args });
  };
  const replaceInOpenForm = async (old, value) => {
    await wait(form, 'display the actual replacement form');
    await evaluate(`(() => {
      const form = ${ui(form)};
      const inputs = form.querySelectorAll('input');
      inputs[0].value = ${JSON.stringify(old)};
      inputs[1].value = ${JSON.stringify(value)};
      form.requestSubmit();
    })()`);
    await waitForForm();
    await seen(page(1), value);
  };
  await resize(1580, 975);
  await openOffice(file, page(1));
  await seen(page(1), originalTitle);
  await photo(1);
  const original = unzipSync(readFileSync(join(project, file)));
  const id = await activeDocument();
  await edit();
  await wait(home, 'display the PPTX editor’s main ribbon');
  await hit('show the arrangement and editing ribbon groups', home);

  const save = '.office-quick-actions button[aria-label="保存"]:not(:disabled)';
  const savePoint = await evaluate(`(() => {
    const box = ${ui(save)}.getBoundingClientRect();
    return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...savePoint, button: 'none' });
  await until(() => evaluate(`/保存 · (⌘S|Ctrl[+]S)/u.test(${ui('[role=tooltip]')}?.textContent ?? '')`), 'paint the operating system save shortcut in its tooltip');
  await shot('checklist-pptx-workbench-save-shortcut');
  passed('PPTX-E012');

  await focus(home);
  await key('ArrowRight');
  await wait(tab('插入', true), 'keyboard arrow selects the next enabled native ribbon tab');
  await until(() => evaluate(`(() => {
    const insert = ${ui(command('幻灯片页码'))};
    const deck = ${ui(page(1))};
    return insert?.closest('[role="group"]')?.getClientRects().length && deck?.getClientRects().length;
  })()`), 'show the Insert command group alongside the live page in the wide Dock');
  await shot('checklist-pptx-workbench-wide-insert-and-slide');
  passed('PPTX-E005', 'PPTX-V120');
  assert.equal(await evaluate('document.activeElement === ' + ui(tab('插入'))), true);
  await key('End');
  await wait(ribbon + ' [role=tab][tabindex="0"][aria-selected="true"]', 'keyboard End moves to the last available ribbon tab');
  await key('Home');
  assert.equal(await evaluate('document.activeElement === ' + ui(home)), true);
  await key('Tab');
  await until(() => evaluate('document.activeElement.closest(".document-ribbon") !== null'), 'Tab reaches another visible ribbon control');
  passed('PPTX-E014');

  await resize(710, 900);
  const menu = ribbon + ' .office-group-overflow:not([hidden])';
  const packed = ribbon + ' .office-group-slot[data-office-group="hidden"] [role=group][aria-label="编辑"]';
  await wait(packed, 'fold the editing group into the narrow Dock overflow');
  await hit('open folded native commands in the narrow editor', menu);
  await hit('choose the actual Editing group', '[role=menuitem][aria-label="编辑"]');
  await hit('reach replace text through the hidden group', popup + ' button[aria-label="替换文字"]');
  await replaceInOpenForm(originalTitle, overflowTitle);
  await shot('checklist-pptx-workbench-narrow-native-command');
  passed('PPTX-E007', 'PPTX-V121');

  await resize(1580, 975);
  await hit('find existing presentation commands', command('查找命令'));
  const search = '.office-command-search input[type=search]';
  await wait(search, 'paint the command search popover');
  await evaluate(`(() => {
    const field = ${ui(search)};
    field.value = '替换文字';
    field.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await hit('open the exact found native command', '.office-command-result[aria-label="替换文字"]:not(:disabled)');
  await replaceInOpenForm(overflowTitle, editedTitle);
  passed('PPTX-E013');

  await hit('switch to the known Home group to pin a native command', home);
  const findButton = command('替换文字');
  await wait(findButton, 'the real ribbon command can be pinned');
  await evaluate(ui(findButton) + '.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }))');
  await hit('pin this presentation editing command', '[role=menuitem][aria-label="固定到快捷工具栏"]');
  const pin = '.office-pinned-actions button[aria-label="替换文字"][data-office-pinned]';
  await wait(pin, 'add the native command to the Quick Access Toolbar');
  await hit('change the native ribbon tab while retaining its pin', tab('插入'));
  await hit('open the same authoring command through its Quick Access entry', pin);
  await wait(form, 'the pinned command opens its original editable controls');
  await key('Escape');
  await gone(form, 'dismiss the pinned native action without modifying the deck');
  passed('PPTX-E004');

  const titleId = await shaped(1, editedTitle);
  await select(1, titleId);
  await focus(shape(1, titleId));
  const base = await read();
  const agentTitle = async () => {
    const owner = await read();
    const selector = { scope: 'text', page: 1, shapeId: titleId };
    // The file browser owns a shared editor tab. Inspect the Agent projection
    // on that tab without granting a separate tool session access to its draft.
    const { content, document } = await host.runtime.dispatch('document.preview', { id, view: 'pptx-agent-ast', selector });
    assert.equal(document.readSource, 'live');
    assert.equal(document.revision, owner.revision);
    return content.pptx.paragraphs.items[0].text;
  };
  const compose = text => call('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
  await key('F2');
  await wait(inline, 'the title uses the real inline slide editor');
  await compose('待取消');
  assert.equal(await agentTitle(), editedTitle);
  assert.match(await evaluate(ui(inline) + '.textContent'), /待取消/u);
  await compose('');
  await key('Escape');
  await gone(inline, 'cancel a provisional IME edit');
  await seen(page(1), editedTitle);
  assert.equal((await read()).revision, base.revision);
  assert.equal(await agentTitle(), editedTitle);
  assert.equal((await read()).cursor, base.cursor);
  passed('PPTX-E016');

  await focus(shape(1, titleId));
  await key('F2');
  await wait(inline, 'reopen the original, untouched native text');
  await call('Input.insertText', { text: ' ' });
  for (const value of ['复', '复核', '复核通过']) {
    await compose(value);
    assert.equal(await agentTitle(), editedTitle);
  }
  assert.equal((await read()).revision, base.revision);
  await call('Input.insertText', { text: '复核通过' });
  await commitSlideText(context);
  await seen(page(1), approvedTitle);
  const committed = await read();
  assert.equal(committed.revision, base.revision + 1);
  assert.equal(committed.cursor, base.cursor + 1);
  assert.equal(await agentTitle(), approvedTitle);
  passed('PPTX-E015');

  await showSlide(2);
  await wait(current(2), 'recognize the second slide’s native selection');
  await seen(page(2), detailTitle);
  const pictureKey = await photo(2);
  const picture = pictureKey.split(':').at(-1);
  const heading = await shaped(2, detailTitle);
  await select(2, picture);
  await hit('select the picture-specific editing tools', pictureTab);
  await wait(imageTools, 'show picture-specific native commands');
  await select(2, heading);
  await gone(pictureTab, 'hide the picture tools when a different object type becomes active');
  assert.equal(await evaluate('Boolean(' + ui(activate(2, heading)) + ')'), true);
  await select(2, picture);
  await hit('return to the independent picture context', pictureTab);
  passed('PPTX-E006');

  await hit('collapse the actual editing ribbon', command('折叠功能区'));
  await wait(ribbon + ' .office-ribbon-body[hidden]', 'collapse the native ribbon body');
  await wait(current(2), 'retain the current page while the ribbon is collapsed');
  await wait(activate(2, picture), 'retain the selected native object while the ribbon is collapsed');
  await hit('expand the actual editing ribbon', command('展开功能区'));
  await wait(current(2), 'restore the ribbon without moving to another slide');
  passed('PPTX-E008');

  await hit('open the document View tools', view);
  if (!(await evaluate('Boolean(' + ui(properties) + ')'))) await hit('show the resizable properties panel', openProperties);
  await wait(resizePane, 'display the native pane resize handle');
  const rect = selector => evaluate(`(() => {
    const r = ${ui(selector)}.getBoundingClientRect();
    return { x:r.x+r.width/2, y:r.y+r.height/2, width:r.width };
  })()`);
  const oldPane = await rect(properties);
  const oldCanvas = await rect('.document-body');
  const beforeSidebar = await read();
  const paneTitle = properties + ' .office-side-title';
  assert.ok((await evaluate(ui(paneTitle) + '.textContent')).includes('对象格式'));
  const zoomInput = '.slide-status-tools input[data-zoom]';
  const normalZoom = await evaluate(ui(zoomInput) + '.value');
  const canvasAnchor = () => evaluate(`(() => {
    const viewport = ${ui('.document-body')}, area = viewport.getBoundingClientRect();
    const paper = ${ui(page(2))}.getBoundingClientRect();
    const x = area.left + viewport.clientLeft + viewport.clientWidth / 2;
    const y = area.top + viewport.clientTop + viewport.clientHeight / 2;
    return { x, y, left:(x-paper.left)/paper.width, top:(y-paper.top)/paper.height, width:paper.width, height:paper.height,
      scrollLeft:viewport.scrollLeft, scrollTop:viewport.scrollTop };
  })()`);
  await valueOf(zoomInput, '180%');
  const zoomed = await until(async () => {
    const frame = await canvasAnchor();
    return frame.width > 1900 && frame;
  },'zoom the active paper before dragging a sidebar');
  await call('Input.dispatchMouseEvent', { type:'mouseWheel', x:zoomed.x, y:zoomed.y, deltaX:85, deltaY:65 });
  const startAnchor = await until(async () => {
    const frame = await canvasAnchor();
    return Math.abs(frame.scrollLeft-zoomed.scrollLeft)>20 && Math.abs(frame.scrollTop-zoomed.scrollTop)>20 && frame;
  },'pan to a non-default anchor on both axes');
  const { x, y } = await rect(resizePane);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x, y, button: 'none' });
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button: 'left', clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: x - 80, y, buttons: 1, button: 'left' });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: x - 80, y, button: 'left', clickCount: 1 });
  await until(async () => (await rect(properties)).width >= oldPane.width + 60
    && (await rect('.document-body')).width <= oldCanvas.width - 60, 'real divider drag expands the slide inspector and reduces available canvas width');
  const anchored = async () => {
    const frame = await canvasAnchor();
    return { x:(frame.left-startAnchor.left)*frame.width, y:(frame.top-startAnchor.top)*frame.height };
  };
  const dragAnchor = await until(async () => {
    const error = await anchored();
    return Math.abs(error.x)<=2 && Math.abs(error.y)<=2 && error;
  },'keep the page coordinate under the viewport center after resizing its sidebar');
  const expanded = (await rect(properties)).width;
  await focus(resizePane);
  await key('ArrowRight');
  await until(async () => Math.abs((await rect(properties)).width-expanded+16)<=2,'decrease the inspector width by keyboard');
  await key('ArrowLeft');
  await until(async () => Math.abs((await rect(properties)).width-expanded)<=2,'restore the chosen inspector width by keyboard');
  await valueOf(zoomInput,normalZoom);
  await shot('checklist-pptx-workbench-independent-pane-width');
  passed('PPTX-E009');

  const details = properties + ' details.slide-property-details';
  const summary = details + ' summary';
  await mouseClick(summary);
  await wait(details+'[open]','expand the slide information inside the property groups');
  await resize(1580,355);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const scrollStart = await until(() => evaluate(`(() => {
    const node = ${ui(properties)}, pane = node.getBoundingClientRect(), title = ${ui(paneTitle)}.getBoundingClientRect();
    const x = pane.left+35, y = pane.bottom-18;
    if (node.scrollHeight > node.clientHeight + 15 && node.contains(document.elementFromPoint(x,y))) return {x,y,
      top: title.top, canvas: ${ui('.document-body')}.scrollTop};
  })()`),'make the expanded properties vertically scrollable in a shorter window');
  await call('Input.dispatchMouseEvent', { type:'mouseWheel', x:scrollStart.x, y:scrollStart.y, deltaX:0, deltaY:223 });
  const scrolled = await until(() => evaluate(`(() => {
    const node = ${ui(properties)};
    return node.scrollTop>15 && {scroll:node.scrollTop, top:${ui(paneTitle)}.getBoundingClientRect().top,
      canvas:${ui('.document-body')}.scrollTop};
  })()`),'scroll the sidebar without scrolling the slide viewport');
  assert.equal(scrolled.top,scrollStart.top);
  assert.equal(scrolled.canvas,scrollStart.canvas);
  await shot('pptx-ui-024-sidebar-scroll');
  await resize(1580,975);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  await wait(details+'[open]','preserve expansion when the full pane height returns');
  await mouseClick(summary);
  await gone(details+'[open]','collapse the slide information independently of its property controls');

  const checkBottomInspector = sideBySide => until(() => evaluate(`(() => {
    const inspector = ${ui(properties)};
    const pane = inspector.getBoundingClientRect();
    const canvas = document.querySelector('.office-center').getBoundingClientRect();
    const title = inspector.querySelector('.office-side-title').getBoundingClientRect();
    const content = inspector.querySelector('.office-side-content').getBoundingClientRect();
    const groups = [...inspector.querySelectorAll('.office-slide-geometry-group')].map(group => group.getBoundingClientRect());
    if (groups.length !== 2) return false;
    const [position, size] = groups;
    const controls = [...inspector.querySelectorAll('.office-slide-geometry-fields input, .office-slide-geometry-fields button:not([data-slide-number-step]), .slide-property-details summary')];
    const aligned = ${sideBySide} ? Math.abs(position.top - size.top) < 1 && position.right <= size.left
      : Math.abs(position.left - size.left) < 1 && position.bottom <= size.top;
    return pane.width > canvas.width && pane.top >= canvas.bottom - 1 && aligned
      && pane.height <= title.height + content.height + 2 && controls.length === 7
      && controls.every(control => {
        const box = control.getBoundingClientRect();
        const target = document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2);
        return control.contains(target) && box.top >= title.bottom - 1 && box.bottom <= pane.bottom
          && (control.tagName !== 'INPUT' || (box.width >= 45 && control.value !== ''));
      });
  })()`), 'show both groups, the angle and the aspect lock without scrolling the compact inspector');
  await resize(510, 900);
  await checkBottomInspector(true);
  await shot('checklist-pptx-workbench-bottom-properties');
  await resize(329, 720);
  await checkBottomInspector(false);
  await shot('checklist-pptx-workbench-narrow-bottom-properties');
  await resize(510, 900);
  await checkBottomInspector(true);
  await wait(activate(2, picture), 'keep the active image while the inspector reflows');
  await hit('open compact editor view controls', '.slide-status-tools button[aria-label="页面与缩放"]');
  await wait('.slide-view-overflow .slide-zoom-controls input[data-zoom]', 'keep the editor zoom field accessible in the compact status bar');
  await key('Escape');
  await gone('.slide-view-overflow', 'close the compact editor view options');
  assert.ok(await evaluate(`(() => {
    const status = document.querySelector('.document-pane .editor-status');
    return status.scrollWidth <= status.clientWidth + 1;
  })()`), 'keep the format and save status visible in the narrow editor');
  await resize(1580, 975);
  await until(async () => Math.abs((await rect(properties)).width - oldPane.width - 80) <= 3,
    'restore the chosen inspector width on returning to the wide Dock');
  const leftField = properties + ' input[aria-label="左（pt）"]';
  await focus(leftField);
  assert.equal(await evaluate('document.activeElement === ' + ui(leftField)),true);
  await wait(activate(2, picture), 'retain the selected native image while its position input owns focus');
  await mouseClick(properties + ' button[aria-label="关闭窗格"]');
  await gone(properties, 'close only the slide properties sidebar');
  await wait(activate(2, picture), 'preserve the target native image after closing the properties sidebar');
  await until(() => evaluate('document.activeElement === ' + ui(shape(2,picture))), 'return keyboard focus to the native image when closing its properties');
  const afterSidebar = await read();
  assert.equal(afterSidebar.revision,beforeSidebar.revision);
  assert.equal(afterSidebar.cursor,beforeSidebar.cursor);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-ui-024-sidebar-proof.json'),
    JSON.stringify({ paneBefore:oldPane.width, paneAfter:expanded, dragAnchor, scroll:{before:scrollStart,after:scrolled}, nativeRevision:afterSidebar.revision },null,2)+'\n');
  passed('PPTX-UI-024 properties grouping, independent scrolling and anchor-preserving divider with focus restoration');
  passed('PPTX-E010');

  await hit('open the standard editing tools for the selected image', home);
  const originals = (await host.runtime.dispatch('document.preview', { id })).content.presentation.slides[1].elements.map(item => item.id);
  await focus(shape(2, picture));
  const modifier = process.platform === 'darwin' ? 4 : 2;
  await key('c', modifier);
  await key('v', modifier);
  const duplicate = await until(async () => {
    const result = (await host.runtime.dispatch('document.preview', { id })).content.presentation.slides[1];
    return result.elements.find(item => !originals.includes(item.id))?.id;
  }, 'find the new native drawing ID created by the command');
  await wait(activate(2, duplicate), 'show the newly duplicated native image selected before changing focus');
  await select(2, heading);
  await hit('undo the native duplicate after a separate selection', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await gone(shape(2, duplicate), 'remove the duplicated native image through undo');
  await wait(activate(2, picture), 'undo restores the pre-transaction native image selection');
  await shot('checklist-pptx-workbench-undo-native-selection');
  passed('PPTX-E017');

  await select(2, heading);
  await hit('redo the identical native image duplicate', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await wait(activate(2, duplicate), 'redo restores the post-transaction selection including the exact duplicated native ID');
  await shot('checklist-pptx-workbench-redo-native-selection');
  passed('PPTX-E018');

  await readable('switch to the preview while the last edited object is on slide two');
  await until(() => evaluate(ui(readerPicker) + '?.value === "2"'), 'keep the active second slide when switching to the reader');
  await seen(page(2), detailTitle);
  const readerNavigation = '.document-reading-controls button[aria-label="幻灯片导航"]';
  const navigationPane = '.office-nav:not([hidden])';
  if (!(await evaluate('Boolean(' + ui(navigationPane) + ')'))) await mouseClick(readerNavigation);
  await mouseClick(navigationPane + ' button[aria-label="关闭窗格"]');
  await gone(navigationPane, 'close the reader navigation without leaving the current slide');
  await until(() => evaluate('document.activeElement === ' + ui(readerNavigation)), 'return focus to the reader navigation button');
  await mouseClick(readerNavigation);
  passed('PPTX-E002');
  await edit();
  await wait(current(2), 'restore the independent previous editor page');
  await wait(activate(2, duplicate), 'restore the independent interactive drawing selection');
  passed('PPTX-E003');

  await saveDocument();
  const bytes = readFileSync(join(project, file));
  const saved = unzipSync(bytes);
  assert.match(Buffer.from(saved['ppt/slides/slide1.xml']).toString(), /复核通过/u);
  assert.match(Buffer.from(saved['ppt/slides/slide2.xml']).toString(), new RegExp('id="' + duplicate + '"', 'u'));
  const changed = new Set(['[Content_Types].xml', 'ppt/slides/slide1.xml', 'ppt/slides/slide2.xml', 'ppt/slides/_rels/slide2.xml.rels']);
  for (const [name, value] of Object.entries(original)) if (!changed.has(name)) assert.deepEqual(saved[name], value, name);
  const copy = Object.keys(saved).find(name => name.endsWith('-paste1.png'));
  assert.ok(copy && readFileSync(join(project, file)).length > 0);
  assert.deepEqual(saved[copy], original[copy.replace('-paste1.png', '.png')]);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'pptx-06-native-workbench-controls.pptx'));
  }
  await reopenSavedOffice(file, '.document-body .slide-surface[data-document-page]:not([hidden])');
  await valueOf(readerPicker, '1');
  await seen(page(1), approvedTitle);
  await edit();
  await showSlide(2);
  await wait(shape(2, duplicate), 'render the original native duplicate after saving and reopening the PPTX');
  await photo(2);
  await wait(pin, 'preserve the Quick Access pins after a fresh native document open');
  await toggleMax(false);
}
