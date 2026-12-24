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
import { enterSlideFormat, selectSlideText, slideFormatInput, slideTextEditor } from './check-pptx-text-input.mjs';

const name = 'pptx-21-text-ranges-symbols-and-fields.pptx';
export const pptxFormatControlFixtures = [name];
const toggleFixture = 'pptx-22-paragraph-properties-and-lists.pptx';
export const pptxToggleFixtures = [toggleFixture];

export async function checkPptxTogglesDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape = paper + ' [data-slide-shape="4"]';
  const editor = shape + ' ' + slideTextEditor;
  const ribbon = '.document-ribbon:not([hidden])';
  const command = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
  const bold = command('加粗');
  const center = command('居中');
  const align = ribbon + ' [role="group"][aria-label="段落对齐"]';
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const note = async () => (await deck()).slides[0].elements.find(shape => shape.id === '4');
  const key = async (key, code, modifiers = 0) => {
    const fields = { key, code: key.length === 1 ? 'Key' + key.toUpperCase() : key, windowsVirtualKeyCode: code, modifiers };
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, ...fields });
  };
  const buttonState = selector => evaluate(`(() => {
    const control = ${ui(selector)};
    if (!control) return;
    const css = getComputedStyle(control);
    const hatch = getComputedStyle(control, '::after');
    return { pressed: control.getAttribute('aria-pressed'), disabled: control.disabled, shortcut: control.getAttribute('aria-keyshortcuts'),
      fill: css.backgroundColor, opacity: css.opacity, hatch: hatch.borderBottomStyle };
  })()`);
  const render = async () => {
    const { revision } = await state();
    await until(() => evaluate(ui(paper) + '?.dataset.documentRevision === ' + JSON.stringify(String(revision))), 'paint the latest native formatting');
  };
  const inline = async (start, end = start) => {
    if (!await evaluate('Boolean(' + ui(editor) + ')')) {
      await mouseClick(shape);
      await key('F2', 113);
    }
    await until(() => evaluate('Boolean(' + ui(editor) + ')'), 'focus an inline editor inside the native shape');
    await evaluate(selectSlideText(ui(editor), start, end));
  };
  const rangeBold = async () => (await note()).textBody.paragraphs[0].runs
    .flatMap(run => [...run.text].map(() => Boolean(run.bold)));
  const expectedAlignments = async () => (await note()).textBody.paragraphs.map(paragraph => paragraph.alignment);
  const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const file = join(project, toggleFixture);
  const original = unzipSync(readFileSync(file));
  await resize(1580, 976);
  await openOffice(toggleFixture, paper);
  await hit('open PPTX edit mode', '.document-mode[aria-label="编辑"]');
  await hit('open the Home format tools', ribbon + ' [role="tab"][aria-label="开始"]');
  await until(async () => (await buttonState(bold))?.disabled, 'disable formatting when no slide text is selected');
  const disabled = await buttonState(bold);
  assert.ok(Number(disabled.opacity) < 1);
  const modifier = process.platform === 'darwin' ? 4 : 2;
  const shortcut = process.platform === 'darwin' ? 'Meta+B' : 'Control+B';
  await inline(17, 22);
  const normal = await until(async () => {
    const current = await buttonState(bold);
    return !current?.disabled && current.pressed === 'false' && current;
  }, 'show the unpressed state for plain selected text');
  assert.equal(normal.shortcut, shortcut);
  const point = await mousePoint(bold);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
  const hovered = await until(async () => {
    const current = await buttonState(bold);
    return current.fill !== normal.fill && current;
  }, 'paint the hover state without toggling the native font');
  assert.equal(hovered.pressed, 'false');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 16, y: 15 });
  await inline(0, 22);
  const mixed = await until(async () => {
    const current = await buttonState(bold);
    return current?.pressed === 'mixed' && current;
  }, 'show a mixed state for styled and plain text together');
  assert.equal(mixed.hatch, 'dashed');
  await shot('pptx-ui-016-mixed-text-toggle');
  const before = await state();
  const shortcutEvent = { key: 'b', code: 'KeyB', windowsVirtualKeyCode: 66, modifiers: modifier };
  await call('Input.dispatchKeyEvent', { type: 'keyDown', ...shortcutEvent });
  await call('Input.dispatchKeyEvent', { type: 'keyDown', autoRepeat: true, ...shortcutEvent });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', ...shortcutEvent });
  await until(async () => (await rangeBold()).slice(0, 22).every(Boolean), 'apply the real platform bold shortcut to exactly the selected text');
  assert.equal((await rangeBold())[22], false);
  const on = await until(async () => {
    const current = await buttonState(bold);
    return current?.pressed === 'true' && current;
  }, 'synchronize the toolbar with the shortcut');
  assert.equal((await state()).cursor, before.cursor + 1);
  await shot('pptx-ui-016-bold-shortcut-pressed');
  await hit('undo the one shortcut transaction', quick('撤销'));
  await until(async () => !(await rangeBold()).slice(0, 22).every(Boolean), 'undo the shortcut without changing adjacent text');
  await render();
  await hit('redo the one shortcut transaction', quick('重做'));
  await until(async () => (await rangeBold()).slice(0, 22).every(Boolean), 'redo precisely the selected font range');
  await render();

  await inline(5);
  await mouseClick(command('右对齐'));
  await until(async () => (await expectedAlignments()).join(' ') === 'right left', 'align just the active paragraph');
  await render();
  await inline(0, (await note()).text.length);
  await until(async () => (await buttonState(command('左对齐')))?.pressed === 'mixed'
    && (await buttonState(command('右对齐')))?.pressed === 'mixed', 'represent both values in the selected paragraph alignment group');
  assert.equal(await evaluate(ui(align) + '?.getAttribute("role")'), 'group');
  assert.equal((await buttonState(command('右对齐'))).hatch, 'dashed');
  await shot('pptx-ui-016-mixed-paragraph-alignment');
  await mouseClick(center);
  await until(async () => (await expectedAlignments()).join(' ') === 'center center', 'apply one alignment to both selected paragraphs');
  await render();
  await inline(2);
  await until(async () => (await buttonState(center))?.pressed === 'true' && (await buttonState(command('右对齐')))?.pressed === 'false',
    'reflect the exclusive active alignment');
  const beforeRepeat = await state();
  await evaluate('window.pptxPreviousAlignmentEditor = ' + ui(editor));
  await mouseClick(center);
  await until(() => evaluate(`Boolean(${ui(editor)} && ${ui(editor)} !== window.pptxPreviousAlignmentEditor
    && document.activeElement === ${ui(editor)})`), 'retain focus after applying the existing alignment').catch(async cause => {
    const info = await evaluate(`({ editor: Boolean(${ui(editor)}), same: ${ui(editor)} === window.pptxPreviousAlignmentEditor,
      focus: document.activeElement?.className, active: document.activeElement === ${ui(editor)},
      caret: getSelection()?.anchorOffset, notice: ${ui('#notice')}?.textContent })`);
    throw new Error(JSON.stringify(info), { cause });
  });
  await render();
  assert.equal((await state()).cursor, beforeRepeat.cursor);

  await hit('open view controls', ribbon + ' [role="tab"][aria-label="视图"]');
  const grid = command('网格');
  const workspace = '.office-workspace';
  const priorView = await state();
  const originalGrid = await evaluate(ui(grid) + '?.getAttribute("aria-pressed")');
  await mouseClick(grid);
  await until(() => evaluate(`${ui(grid)}.getAttribute('aria-pressed') !== ${JSON.stringify(originalGrid)}
    && ${ui(grid)}.getAttribute('aria-pressed') === ${ui(workspace)}.dataset.grid`),
    'synchronize the actual grid with its toggle');
  assert.equal((await state()).revision, priorView.revision);
  const gridMenu = command('网格与吸附');
  const snap = label => '#overlays [role="menuitemcheckbox"][aria-label=' + JSON.stringify(label) + ']';
  const beforeSnapping = (await deck()).viewProperties;
  await hit('open the independent snap switches', gridMenu);
  const snapState = label => evaluate(`(() => {
    const item = ${ui(snap(label))};
    return item && { checked: item.getAttribute('aria-checked'), indicator: Boolean(item.querySelector('.menu-check-indicator > .icon')) };
  })()`);
  const oldSnap = await snapState('吸附到网格');
  assert.deepEqual(oldSnap, { checked: String(beforeSnapping.snapToGrid === true), indicator: beforeSnapping.snapToGrid === true });
  await mouseClick(snap('吸附到网格'));
  await until(async () => (await deck()).viewProperties.snapToGrid !== beforeSnapping.snapToGrid, 'write the independent snap-to-grid setting');
  await render();
  assert.equal((await state()).cursor, priorView.cursor + 1);
  await hit('read the checked state after the native toggle', gridMenu);
  const nowSnap = await snapState('吸附到网格');
  assert.deepEqual(nowSnap, { checked: String(oldSnap.checked !== 'true'), indicator: oldSnap.checked !== 'true' });
  const smartSnap = await snapState('智能对齐线');
  assert.equal(smartSnap.checked, String(beforeSnapping.snapToObjects === true));
  await shot('pptx-ui-016-grid-checkmark');
  await key('Escape', 27);
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  const changed = [...new Set([...Object.keys(original), ...Object.keys(saved)])]
    .filter(part => !Buffer.from(original[part] ?? []).equals(Buffer.from(saved[part] ?? []))).sort();
  await reopenSavedOffice(toggleFixture, paper);
  assert.ok((await rangeBold()).slice(0, 22).every(Boolean));
  assert.deepEqual(await expectedAlignments(), ['center', 'center']);
  assert.equal((await deck()).viewProperties.snapToGrid, nowSnap.checked === 'true');
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const stage = '.office-slideshow[open] [data-presentation-shape="4"]';
  await until(() => evaluate(`Array.from(${ui(stage)}?.querySelectorAll('.slide-text-paragraph') ?? []).length === 2
      && [...${ui(stage)}.querySelectorAll('.slide-text-paragraph')].every(line => getComputedStyle(line).textAlign === 'center')`),
    'confirm both paragraph choices in the actual reopened presentation');
  await shot('pptx-ui-016-native-toggle-saved-on-stage');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-ui-016-native-toggles-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-ui-016-toggle-proof.json'), JSON.stringify({
      disabled, normal, hovered, mixed, on, shortcutTransactions: 1, oldSnap, nowSnap, smartSnap, changed,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-016 mixed and pressed states, one platform shortcut transaction, exclusive paragraph alignment, and independent checked grid toggles');
}

export async function checkPptxFormatControlsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const paper = page => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
  const ribbon = '.document-ribbon';
  const quickColor = '.office-slide-quick-tools button[data-office-command-id="Font color"]';
  const form = '.form-popover';
  const tab = label => hit(label, `${ribbon} [role="tab"][aria-label="${label}"]`);
  const key = async (key, code, modifiers = 0) => {
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key, code: key.length > 1 ? key : 'Key' + key.toUpperCase(),
        windowsVirtualKeyCode: code, modifiers });
    }
  };
  const pointAt = async selector => {
    const point = await mousePoint(selector);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
    return point;
  };
  const list = label => `.slide-format-options[aria-label="${label}"]`;
  const option = (label, value) => `${list(label)} [data-value="${value}"]`;
  const showList = async (field, label) => {
    await mouseClick(field + ' + .slide-format-toggle');
    await until(() => evaluate(`${ui(field)}?.getAttribute('aria-expanded') === 'true' && Boolean(${ui(list(label))})`),
      'open the anchored ' + label + ' list');
  };
  const focus = (target, description) => until(() => evaluate(`document.activeElement === ${ui(target)}`), description);
  const openMode = async () => {
    await hit('edit the presentation', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'finish entering presentation edit mode');
  };
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const presentation = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const note = async () => (await presentation()).slides[0].elements.find(node => node.name === 'Working note');
  const start = 6, end = 8;
  const runInfo = note => note.textBody.paragraphs[0].runs.flatMap(({ text, fontFamily, fontSize, bold, italic, color }) =>
    [...text].map(char => ({ char, fontFamily, fontSize, bold: Boolean(bold), italic: Boolean(italic), color })));
  const history = async (label, cursor) => {
    await hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
    const revision = await until(async () => {
      const current = await state();
      return current.cursor === cursor && current.revision;
    }, 'reach native history cursor ' + cursor).catch(async error => {
      throw new Error(JSON.stringify({ cursor: (await state()).cursor, notice: await evaluate("document.querySelector('#notice')?.textContent") }),
        { cause: error });
    });
    await until(() => evaluate(`${ui(paper(1))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'render the new native revision in the editor');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  await resize(1720, 950);
  await openOffice(name, paper(1));
  await openMode();
  await tab('开始');
  const pages = (await presentation()).slides;
  const originalPackage = unzipSync(readFileSync(join(project, name)));
  const base = await state();
  const original = await note();
  const drawing = paper(1) + ` [data-slide-shape="${original.id}"]`;
  const editor = drawing + ' > ' + slideTextEditor;
  const font = slideFormatInput('字体');
  const size = slideFormatInput('字号');
  const rangeFocus = () => until(() => evaluate(`document.activeElement === ${ui(editor)} && window.getSelection().toString() === 'AF'`),
    'restore AF in the original drawing editor');
  const selectRange = async () => {
    await hit('select the original text drawing', drawing);
    await evaluate(`${ui(drawing)}.focus()`);
    await key('F2', 113);
    await focus(editor, 'enter the inline editor');
    await evaluate(selectSlideText(ui(editor), start, end));
    await rangeFocus();
  };
  const unchanged = async cursor => assert.equal((await state()).cursor, cursor ?? base.cursor);
  const styledSegment = offset => drawing + ` [data-slide-text-offset="${offset}"]`;
  const renderedFont = (offset = start) => evaluate(`(() => {
    const span = [...${ui(drawing)}.querySelectorAll('[data-slide-text-offset]')].find(run => {
      const first = Number(run.dataset.slideTextOffset);
      return first <= ${offset} && first + Number(run.dataset.slideTextLength) > ${offset};
    });
    return getComputedStyle(span).fontFamily;
  })()`);

  const objectTools = '#overlays .office-slide-quick-tools[aria-label="幻灯片对象快捷工具"]';
  const textTools = '#overlays .office-slide-quick-tools[aria-label="幻灯片选区格式栏"]';
  const boxOf = selector => evaluate(ui(selector) + '.getBoundingClientRect().toJSON()');
  const moveTo = point => call('Input.dispatchMouseEvent', { type:'mouseMoved', ...point });
  const physical = (type, point) => call('Input.dispatchMouseEvent', {
    type, ...point, button:'left', buttons:type==='mouseReleased'?0:1, clickCount:1,
  });
  const waitMs = duration => new Promise(resolve=>setTimeout(resolve,duration));
  const frame = await boxOf(drawing);
  const pick = await until(() => evaluate(`(() => {
    const node = ${ui(drawing)}, bounds=node.getBoundingClientRect();
    for (const xRatio of [.87,.93,.12,.61]) for (const yRatio of [.79,.88,.16,.93]) {
      const x=bounds.left+bounds.width*xRatio, y=bounds.top+bounds.height*yRatio;
      const hit=document.elementFromPoint(x,y);
      if (hit?.closest('[data-slide-shape]') === node && !hit.closest('[data-slide-text-offset]')) return {x,y};
    }
  })()`),'identify a real object hit outside the authored text');
  await physical('mousePressed',pick);
  assert.equal(await evaluate('Boolean(' + ui(objectTools) + ')'),false);
  await physical('mouseReleased',pick);
  await until(() => evaluate('Boolean(' + ui(objectTools) + ')'),'show the object toolbar when the click is complete');
  const objectBox = await boxOf(objectTools);
  assert.ok(objectBox.bottom < frame.top-15,JSON.stringify({objectBox,frame}));
  const cross = {x:objectBox.left+objectBox.width/2,y:objectBox.bottom+4};
  await moveTo(cross);
  await waitMs(90);
  assert.equal(await evaluate('Boolean(' + ui(objectTools) + ')'),true);
  await moveTo({x:cross.x,y:objectBox.top+objectBox.height/2});
  await waitMs(320);
  assert.equal(await evaluate('Boolean(' + ui(objectTools) + ') && document.activeElement === ' + ui(drawing)),true);
  await shot('pptx-ui-022-object-toolbar-pointer-entered');
  const away = await until(() => evaluate(`(() => {
    const surface=${ui(paper(1))}, bounds=surface.getBoundingClientRect();
    for (const fy of [.82,.72,.92,.54]) for (const fx of [.92,.84,.67,.1]) {
      const x=bounds.left+bounds.width*fx, y=bounds.top+bounds.height*fy;
      if (document.elementFromPoint(x,y)===surface) return {x,y};
    }
  })()`),'locate blank slide paper outside the object, handles and toolbar');
  await moveTo(away);
  assert.equal(await evaluate('Boolean(' + ui(objectTools) + ')'),true);
  await until(() => evaluate('!' + ui(objectTools)),'retire the object toolbar after the pointer leaves its region');

  await key('F2',113);
  await focus(editor,'focus the original inline editor first');
  const glyphPoint = (offset,fraction) => evaluate(`(() => {
    const run=[...${ui(editor)}.querySelectorAll('[data-slide-text-offset]')].find(node => {
      const index = Number(node.dataset.slideTextOffset);
      return index <= ${offset} && ${offset} < index + Number(node.dataset.slideTextLength);
    });
    const walker=document.createTreeWalker(run,NodeFilter.SHOW_TEXT);
    let index=${offset}-Number(run.dataset.slideTextOffset);
    for (let leaf=walker.nextNode(); leaf; leaf=walker.nextNode()) {
      if (index >= leaf.length) { index-=leaf.length; continue; }
      const range=document.createRange();
      range.setStart(leaf,index);
      range.setEnd(leaf,index+1);
      const box=range.getBoundingClientRect();
      return {x:box.left+box.width*${fraction},y:box.top+box.height/2};
    }
  })()`);
  const dragSelection = async () => {
    const startHit = await glyphPoint(start,.12), endHit = await glyphPoint(end-1,.88);
    await physical('mousePressed',startHit);
    await physical('mouseMoved',endHit);
    await rangeFocus();
    await waitMs(80);
    assert.equal(await evaluate('Boolean(' + ui(textTools) + ')'),false);
    await physical('mouseReleased',endHit);
    await until(() => evaluate('Boolean(' + ui(textTools) + ')'),'place the text toolbar when the real text-selection gesture finishes');
    await rangeFocus();
    return { startHit, endHit };
  };
  const { startHit, endHit } = await dragSelection();
  const selectionRect = await evaluate('window.getSelection().getRangeAt(0).getBoundingClientRect().toJSON()');
  const toolbarRect = await boxOf(textTools);
  assert.ok(toolbarRect.bottom < selectionRect.top-2 && Math.abs(toolbarRect.left-selectionRect.left)<3,
    JSON.stringify({selectionRect,toolbarRect}));
  await moveTo({x:toolbarRect.left+toolbarRect.width/2,y:toolbarRect.top+toolbarRect.height/2});
  await waitMs(320);
  await rangeFocus();
  assert.equal(await evaluate('Boolean(' + ui(textTools) + ')'),true);
  await shot('pptx-ui-022-text-toolbar-at-selected-glyphs');
  await moveTo(away);
  await until(() => evaluate('!' + ui(textTools)),'hide the floating text controls after their grace period');
  await rangeFocus();
  await physical('mousePressed',away);
  await physical('mouseReleased',away);
  await until(() => evaluate('!' + ui(editor) + ' && !' + ui(textTools)),'clear the editor and toolbar after clicking blank slide paper');
  assert.equal((await state()).revision,base.revision);

  await selectRange();
  const originalFont = await renderedFont();
  await mouseClick(font);
  await focus(font, 'move focus from the selection into the font input');
  const selectAll = { key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers: process.platform === 'darwin' ? 4 : 2 };
  await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...selectAll, commands: ['selectAll'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', ...selectAll });
  const [inputStart, inputEnd, inputLength] = await evaluate(`[${ui(font)}.selectionStart, ${ui(font)}.selectionEnd, ${ui(font)}.value.length]`);
  assert.ok(inputLength > 0);
  assert.deepEqual([inputStart, inputEnd], [0, inputLength]);
  await key('Backspace', 8);
  await call('Input.insertText', { text: 'Ge' });
  await until(() => evaluate(`${ui(font)}?.value === 'Ge' && Boolean(${ui(option('字体', 'Georgia'))})`), 'filter fonts in the independent input');
  assert.deepEqual(await evaluate(`[...${ui(list('字体'))}.querySelectorAll('[role=option]')].map(item => item.dataset.value)`), ['Georgia']);
  await pointAt(option('字体', 'Georgia'));
  await until(async () => (await renderedFont()).includes('Georgia'), 'preview the candidate on just the original characters');
  assert.ok(!(await renderedFont(0)).includes('Georgia'));
  await unchanged();
  assert.deepEqual(await note(), original);
  await shot('pptx-ui-017-font-hover');
  await pointAt(font);
  await until(async () => await renderedFont() === originalFont, 'restore the canvas when the pointer leaves the candidate');
  await key('Escape', 27);
  await rangeFocus();
  await unchanged();
  await mouseClick(font);
  await evaluate(`${ui(font)}.select()`);
  await call('Input.insertText', { text: 'Ge' });
  await key('ArrowDown', 40);
  assert.equal(await evaluate(`document.getElementById(${ui(font)}.getAttribute('aria-activedescendant')).dataset.value`), 'Georgia');
  await key('Enter', 13);
  await rangeFocus();
  await until(async () => runInfo(await note()).slice(start, end).every(run => run.fontFamily === 'Georgia'), 'write Georgia only to AF');
  const afterFont = runInfo(await note());
  await unchanged(base.cursor + 1);
  await showList(font, '字体');
  assert.equal(await evaluate(`${ui(option('字体', 'Georgia'))}.getAttribute('aria-selected')`), 'true');
  await key('Escape', 27);
  await rangeFocus();

  await showList(size, '字号');
  const canvasScroll = () => evaluate(`(() => {
    const body = ${ui('.document-body')};
    return [body.scrollLeft, body.scrollTop];
  })()`);
  const beforeListWheel = await canvasScroll();
  const wheelAt = await mousePoint(list('字号'));
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...wheelAt, deltaX: 0, deltaY: 169 });
  const scrolled = await until(() => evaluate(`${ui(list('字号'))}.scrollTop || undefined`), 'scroll the point sizes inside the popup');
  assert.deepEqual(await canvasScroll(), beforeListWheel);
  await key('ArrowDown', 40);
  const down = await evaluate(`${ui(size)}.getAttribute('aria-activedescendant')`);
  await key('ArrowUp', 38);
  assert.notEqual(await evaluate(`${ui(size)}.getAttribute('aria-activedescendant')`), down);
  await key('Escape', 27);
  await rangeFocus();
  await enterSlideFormat(context, size, '0');
  assert.equal(await evaluate(`${ui(size)}.getAttribute('aria-invalid')`), 'true');
  await unchanged(base.cursor + 1);
  await key('Escape', 27);
  await rangeFocus();
  await enterSlideFormat(context, size, '27.5');
  await until(async () => runInfo(await note()).slice(start, end).every(run => run.fontSize === 27.5), 'write an authored fractional point size');
  const afterSize = runInfo(await note());
  await rangeFocus();
  await unchanged(base.cursor + 2);

  const compactHeight = await evaluate(`Math.ceil(${ui(size)}.getBoundingClientRect().bottom + 26)`);
  await resize(1720, compactHeight);
  await showList(size, '字号');
  const flipped = await evaluate(`(() => {
    const field = ${ui(size)}.getBoundingClientRect(), popup = ${ui(list('字号'))}.getBoundingClientRect();
    return { viewport: { width: innerWidth, height: innerHeight }, fieldTop: field.top,
      left: popup.left, right: popup.right, top: popup.top, bottom: popup.bottom };
  })()`);
  assert.ok(flipped.top >= 0 && flipped.left >= 0 && flipped.right <= flipped.viewport.width
    && flipped.bottom < flipped.fieldTop, JSON.stringify(flipped));
  await shot('pptx-ui-017-listbox-flipped');
  await key('Escape', 27);
  await resize(1720, 950);

  const style = ':is(.document-ribbon,.office-group-popup) [data-slide-format-input][aria-label="字体样式"]';
  if (!await evaluate(`Boolean(${ui(style)}?.getClientRects().length && !${ui(style)}.closest('[inert]'))`)) {
    const group = ribbon + ' button.office-group-trigger[aria-label="字符"]:not([inert])';
    if (await evaluate(`Boolean(${ui(group)}?.getClientRects().length)`)) await mouseClick(group);
    else {
      await hit('open the ribbon overflow', ribbon + ' button.office-group-overflow:not([hidden])');
      await hit('open the Characters group', '[role=menuitem][aria-label="字符"]');
    }
  }
  await mouseClick(style);
  await evaluate(`${ui(style)}.select()`);
  await call('Input.insertText', { text: '粗' });
  await until(() => evaluate(`Boolean(${ui(option('字体样式', '粗斜体'))})`), 'filter character styles by their localized names');
  await pointAt(option('字体样式', '粗斜体'));
  await until(() => evaluate(`getComputedStyle(${ui(styledSegment(start))}).fontWeight === '700'
    && getComputedStyle(${ui(styledSegment(start))}).fontStyle === 'italic'`), 'preview the combined character style in place');
  await unchanged(base.cursor + 2);
  await mouseClick(option('字体样式', '粗斜体'));
  await rangeFocus();
  await until(async () => runInfo(await note()).slice(start, end).every(run => run.bold && run.italic), 'commit the chosen character style');
  const afterStyle = runInfo(await note());
  passed('PPTX-UI-017 font, size and style filtering, keyboard navigation, viewport flip and reversible hover');

  // Committing a style restores the range without reopening the floating tools.
  // Their next activation belongs to a new gesture, at the reformatted glyphs.
  await key('ArrowLeft', 37);
  await until(() => evaluate(`document.activeElement === ${ui(editor)} && window.getSelection().isCollapsed`),
    'collapse the previous range before starting a new selection');
  await dragSelection();
  await unchanged(base.cursor + 3);
  await until(() => evaluate(`Boolean(${ui(quickColor)})`), 'show the floating color action at the selected text');
  await mouseClick(quickColor);
  await focus(form + ' input[type=color]', 'move focus into the scoped font color popup');
  await valueOf(form + ' input[type=color]', '#117873');
  await key('Escape', 27);
  await rangeFocus();
  await unchanged(base.cursor + 3);
  const rightClick = async () => {
    const point = await mousePoint(styledSegment(start));
    for (const type of ['mousePressed', 'mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, ...point, button: 'right', clickCount: 1 });
    }
    await until(() => evaluate(`Boolean(${ui('.menu-with-toolbar [role=menu]')})`), 'open the text context menu at AF');
  };
  await rightClick();
  await key('Escape', 27);
  await rangeFocus();
  await rightClick();
  await mouseClick('.menu-with-toolbar button[data-office-command-id="Font color"]');
  await valueOf(form + ' input[type=color]', '#623d88');
  await hit('confirm the original range color', form + ' button[type=submit]');
  await waitForForm();
  await rangeFocus();
  const painted = await until(async () => {
    const formatted = runInfo(await note());
    return formatted.slice(start, end).every(run => String(run.color).toUpperCase() === '#623D88') && formatted;
  }, 'apply the color only to the original text range');
  const oldRuns = runInfo(original);
  assert.deepEqual(painted.filter((_, index) => index < start || index >= end), oldRuns.filter((_, index) => index < start || index >= end));
  passed('PPTX-UI-005 text selection preserved through the palette and context menu');

  await tab('动画');
  const add = ribbon + ' button[data-office-command-id="Add animation"]:not(:disabled)';
  await mouseClick(add);
  await valueOf(form + ' input[aria-label="持续（毫秒）"]', '875');
  await focus(form + ' input[aria-label="延迟（毫秒）"]', 'focus the scoped animation controls');
  await key('Escape', 27);
  await rangeFocus();
  await unchanged(base.cursor + 4);
  await mouseClick(add);
  await valueOf(form + ' input[aria-label="持续（毫秒）"]', '725');
  await hit('confirm the selected drawing animation', form + ' button[type=submit]');
  await waitForForm();
  const animation = await until(async () => (await presentation()).slides[0].animations?.find(effect =>
    effect.targetShapeId === original.id && effect.durationMs === 725), 'attach the confirmed animation to the right drawing');
  const onDrawing = await evaluate(`Boolean(${ui(drawing)}?.contains(document.activeElement) && ${ui(drawing)}.classList.contains('office-active-object'))`);
  assert.equal(onDrawing, true);
  await rangeFocus();
  await unchanged(base.cursor + 5);
  await history('撤销', base.cursor + 4);
  assert.ok(!(await presentation()).slides[0].animations?.some(effect => effect.id === animation.id));
  const textHistory = [oldRuns, afterFont, afterSize, afterStyle, painted];
  for (const [label, values] of [['撤销', [3, 2, 1, 0]], ['重做', [1, 2, 3, 4]]]) {
    for (const offset of values) {
      await history(label, base.cursor + offset);
      assert.deepEqual(runInfo(await note()), textHistory[offset]);
    }
  }
  await history('重做', base.cursor + 5);
  assert.ok((await presentation()).slides[0].animations?.some(effect => effect.id === animation.id));

  await selectRange();
  await mouseClick(add);
  await until(() => evaluate(`Boolean(${ui(form + ' select[aria-label="效果"]')})`), 'reopen the same drawing animation controls before the stale-target check');
  await hit('change to another slide while the animation control is open', '.office-nav [data-slide-number="2"]');
  await until(() => evaluate(`Boolean(${ui(paper(2))}) && !${ui(form)}`), 'dismiss controls from the previous slide');
  await unchanged(base.cursor + 5);
  await hit('return to the slide with the formatted range', '.office-nav [data-slide-number="1"]');
  await tab('开始');
  await selectRange();
  await showList(font, '字体');
  await mouseClick('.office-nav [data-slide-number="2"]');
  await until(() => evaluate(`Boolean(${ui(paper(2))}) && !${ui(list('字体'))}`), 'close the font list when its slide changes');
  await unchanged(base.cursor + 5);
  await hit('return to the original slide for the access-mode check', '.office-nav [data-slide-number="1"]');
  await selectRange();
  await showList(size, '字号');
  await hit('withdraw edit access while the size list is open', '.document-mode[aria-label="只读"]');
  await until(() => evaluate(`Boolean(${ui('.document-reading-controls:not([hidden])')}) && !${ui(list('字号'))}`),
    'drop the editable size control as soon as the presentation is read-only');
  await unchanged(base.cursor + 5);
  await openMode();
  await saveDocument();
  await reopenSavedOffice(name, paper(1));
  assert.deepEqual(runInfo(await note()), painted);
  assert.ok((await presentation()).slides[0].animations?.some(effect => effect.id === animation.id && effect.targetShapeId === original.id));
  const saved = unzipSync(readFileSync(join(project, name)));
  for (const part of [pages[0].layout.partPath, pages[0].master.partPath]) assert.deepEqual(saved[part], originalPackage[part]);
  await openMode();
  await tab('放映');
  await hit('play back the saved presentation from its first slide', ribbon + ' button[aria-label="从头放映"]');
  const stage = `.office-slideshow[open] .office-slideshow-viewport [data-presentation-shape="${original.id}"]`;
  const next = '.office-slideshow[open] button[aria-label="下一页"]';
  await until(() => evaluate(`Boolean(${ui(stage)})`), 'show the formatted drawing in a real slideshow');
  if (await evaluate(`getComputedStyle(${ui(stage)}).opacity === '0'`)) await mouseClick(next);
  await until(() => evaluate(`Boolean(${ui(stage)}) && Number(getComputedStyle(${ui(stage)}).opacity) > 0.99`),
    'display the authored drawing after its animation cue');
  const stageText = await evaluate(`[...${ui(stage)}.querySelectorAll('.slide-text-box span')].slice(0, 12).map(run => ({
    text: run.textContent, font: getComputedStyle(run).fontFamily, color: getComputedStyle(run).color,
  }))`);
  assert.ok(stageText.some(run => ['A', 'F', 'AF'].includes(run.text) && run.font.includes('Georgia') && run.color === 'rgb(98, 61, 136)'));
  await shot('pptx-ui-005-range-on-stage');
  await hit('close the actual slideshow', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(join(project, name), join(savedChecklistSamples, 'toolbar-formatting-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'toolbar-formatting-proof.json'), JSON.stringify({
      range: { start, end }, original: oldRuns, formatted: painted, list: { scrolled, flipped, canvasScroll: beforeListWheel },
      miniToolbar: { frame, objectBox, selectionRect, toolbarRect, startHit, endHit }, animation, stage: stageText,
    }, null, 2) + '\n');
  }
  await toggleMax(false);
  passed('PPTX-UI-022 pointer release, glyph anchoring, hover grace and native formatting playback');
  passed('PPTX-UI-005 PPTX-UI-017 toolbar focus, filtering, preview, selection, history and saved output');
}
