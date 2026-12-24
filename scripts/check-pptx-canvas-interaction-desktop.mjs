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
import { copyFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';
import { slideFormatInput } from './check-pptx-text-input.mjs';

const layers = 'pptx-02-shapes-groups-and-layering.pptx';
const groups = 'pptx-27-decorative-reading-order-and-group-layers.pptx';
const tables = 'pptx-07-tables-and-charts.pptx';
const text = 'pptx-18-canvas-geometry-and-groups.pptx';
const pictures = 'pptx-06-embedded-pictures-and-links.pptx';
const media = 'pptx-55-audio-video-captions.pptx';
export const pptxCanvasInteractionFixtures = [layers, groups, tables, text, pictures, media];

export async function checkPptxCanvasInteractionDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const page = index => `.document-body .slide-surface[data-document-page="${index}"]:not([hidden])`;
  const shape = (index, id) => `${page(index)} [data-slide-shape="${id}"]`;
  const quick = '.office-slide-quick-tools';
  const inspector = '.office-properties:not([hidden])';
  const editor = selector => selector + ' [data-slide-inline-editor]';
  const rev = async () => {
    const { revision, cursor, dirty } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    return { revision, cursor, dirty };
  };
  const projection = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  const open = async name => {
    await openOffice(name, '.document-body .slide-surface:not([hidden])');
    if (await evaluate(`Boolean(${ui('.document-mode[aria-label="编辑"]')})`)) {
      await hit('enable slide editing', '.document-mode[aria-label="编辑"]');
    }
    await until(() => visible('.document-mode[aria-label="只读"]:not([aria-busy])'), 'finish entering the editor for ' + name);
    if (!await evaluate(`Boolean(${ui(nav(1) + '[aria-current="page"]')})`)) {
      await hit('return to the first slide of ' + name, nav(1));
    }
    await until(() => visible(page(1) + ' [data-slide-shape]'), 'paint page one in the editor for ' + name);
    const { revision } = await rev();
    await until(() => evaluate(`${ui(page(1))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'render all active page assets before measuring pointer positions');
    await evaluate('document.fonts.ready.then(() => true)');
    await settle();
  };
  const point = (selector, reject = '', below = '') => until(() => evaluate(`(() => {
    const node = ${ui(selector)};
    const box = node?.getBoundingClientRect();
    if (!box?.height || !box.width) return;
    for (const fraction of [.5, .15, .85, .3, .7, .06, .94]) for (const x of [.5, .12, .88, .25, .75, .04, .96]) {
      const at = { x: box.x + box.width * x, y: box.y + box.height * fraction };
      const hit = document.elementFromPoint(at.x, at.y);
      if (!hit || !node.contains(hit) || (${JSON.stringify(reject)} && hit.closest(${JSON.stringify(reject)}))) continue;
      if (${JSON.stringify(below)} && !document.elementsFromPoint(at.x, at.y)
        .some(element => element.closest(${JSON.stringify(below)}))) continue;
      return at;
    }
  })()`), 'find a visible, browser-hit-tested part of ' + selector);
  const blank = index => until(() => evaluate(`(() => {
    const surface = ${ui(page(index))};
    const box = surface?.getBoundingClientRect();
    if (!box?.width) return;
    for (const x of [.08, .25, .50, .7, .9]) for (const y of [.88, .74, .51, .3]) {
      const at = { x: box.x + box.width * x, y: box.y + box.height * y };
      if (document.elementFromPoint(at.x, at.y) === surface) return at;
    }
  })()`), 'find blank canvas on slide ' + index);
  const move = (at, buttons = 0) => call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...at, buttons });
  const down = (at, clickCount = 1, modifiers = 0, button = 'left') => call('Input.dispatchMouseEvent',
    { type: 'mousePressed', ...at, button, buttons: button === 'left' ? 1 : 2, clickCount, modifiers });
  const up = (at, clickCount = 1, modifiers = 0, button = 'left') => call('Input.dispatchMouseEvent',
    { type: 'mouseReleased', ...at, button, clickCount, modifiers });
  const click = async (at, count = 1, modifiers = 0) => {
    await move(at);
    await down(at, count, modifiers);
    await up(at, count, modifiers);
  };
  const key = async (key, code) => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, code: key, windowsVirtualKeyCode: code });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, code: key, windowsVirtualKeyCode: code });
  };
  const esc = () => key('Escape', 27);
  const active = (index, ...ids) => until(() => evaluate(`JSON.stringify(
    [...document.querySelectorAll(${JSON.stringify(page(index) + ' .office-active-object[data-slide-shape]')})].map(node => node.dataset.slideShape)
  ) === ${JSON.stringify(JSON.stringify(ids))}`), 'selected drawing identities are ' + ids.join(','));
  const hover = (index, ...ids) => until(() => evaluate(`JSON.stringify(
    [...document.querySelectorAll(${JSON.stringify(page(index) + ' [data-slide-hover]')})].map(node => node.dataset.slideShape)
  ) === ${JSON.stringify(JSON.stringify(ids))}`), 'hovered drawing identities are ' + ids.join(','));
  const focused = selector => until(() => evaluate(`document.activeElement === ${ui(selector)}`), 'focus ' + selector);
  const visible = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const nav = index => '.office-nav [data-slide-number="' + index + '"]';
  const outline = selector => evaluate(`(() => {
    const style = getComputedStyle(${ui(selector)});
    return [style.outlineStyle, style.outlineWidth, style.outlineColor, style.getPropertyValue('--slide-guide').trim()];
  })()`);

  await resize(1600, 960);
  await switchDesktopTheme(context, '深色', 'dark');
  await open(layers);
  const layerRev = await rev();
  const lower = shape(1, '5'), upper = shape(1, '6');
  const lowerPoint = await point(lower, '[data-slide-text-offset], button');
  const overlapPoint = await point(upper, '[data-slide-text-offset], button', lower);
  await move(await blank(1));
  await hover(1);
  await move(lowerPoint);
  await hover(1, '5');
  const darkHover = await outline(lower);
  assert.deepEqual(darkHover.slice(0, 2), ['solid', '1px']);
  await move(overlapPoint);
  await hover(1, '6');
  await active(1);
  await shot('pptx-ui-003-overlapping-object-hover');
  assert.deepEqual(await rev(), layerRev);

  await move(lowerPoint);
  await down(lowerPoint);
  await move(overlapPoint, 1);
  await active(1, '5');
  await hover(1, '5');
  assert.equal(await evaluate(`document.elementFromPoint(${overlapPoint.x}, ${overlapPoint.y})?.closest('[data-slide-shape]')?.dataset.slideShape`), '6');
  await esc();
  await up(overlapPoint);
  await move(overlapPoint);
  await hover(1, '6');
  await active(1, '5');
  assert.deepEqual(await rev(), layerRev);
  await click(await blank(1));
  await active(1);
  await hover(1);
  await switchDesktopTheme(context, '浅色', 'light');
  await move(await point(upper));
  await hover(1, '6');
  const lightHover = await outline(upper);
  assert.deepEqual(lightHover.slice(0, 2), ['solid', '1px']);
  assert.notEqual(lightHover[2], darkHover[2]);
  await click(await point(upper, '[data-slide-text-offset], button', lower));
  await active(1, '6');
  await until(() => visible(quick), 'open tools for the top object');
  const selectedTools = await evaluate(`${ui(quick)}?.innerHTML`);
  await move(await point(lower, '[data-slide-text-offset], button'));
  await hover(1, '5');
  await active(1, '6');
  assert.equal(await evaluate(`${ui(quick)}?.innerHTML`), selectedTools);
  await move(await blank(1));
  await hover(1);
  await active(1, '6');
  await click(await point('.document-ribbon [data-office-tab="view"]'));
  await click(await point('.document-ribbon button[aria-label="选择窗格"]'));
  await click(await point(inspector + ' [data-slide-object="5"] .office-nav-item'));
  await active(1, '5');
  await click(await point(inspector + ' [data-slide-object="6"] .office-nav-item'));
  await active(1, '6');
  await click(await point(inspector + ' button[aria-label="关闭窗格"]'));
  assert.deepEqual(await rev(), layerRev);

  const nativeUpper = async () => (await projection()).slides[0].elements.find(drawing => drawing.id === '6');
  const originalFill = (await nativeUpper()).fill;
  await click(await point('.document-ribbon [data-office-tab="shape"]'));
  await click(await point('.document-ribbon button[aria-label="无填充"]'));
  await until(async () => (await nativeUpper()).fill.kind === 'none' && await visible(upper + '.office-slide-unfilled-shape'),
    'paint the native no-fill rectangle in the editor');
  const nativeNoFill = (await nativeUpper()).fill;
  await click(await blank(1));
  await active(1);
  const unfilled = await evaluate(`(() => {
    const lower = ${ui(lower)}.getBoundingClientRect(), upper = ${ui(upper)}.getBoundingClientRect();
    const center = {
      x: (Math.max(lower.left, upper.left) + Math.min(lower.right, upper.right)) / 2,
      y: (Math.max(lower.top, upper.top) + Math.min(lower.bottom, upper.bottom)) / 2,
    };
    const near = { x: (upper.left + upper.right) / 2, y: upper.top - 3 };
    const far = { ...near, y: upper.top - 9 };
    const hit = ({ x, y }) => document.elementFromPoint(x, y)?.closest('[data-slide-shape]')?.dataset.slideShape;
    return { center, near, far, centerDrawing: hit(center), nearDrawing: hit(near), farDrawing: hit(far) };
  })()`);
  assert.equal(unfilled.centerDrawing, '5');
  assert.equal(unfilled.nearDrawing, '6');
  assert.notEqual(unfilled.farDrawing, '6');
  await click(unfilled.center);
  await active(1, '5');
  if (await visible(quick)) await esc();
  assert.equal(await evaluate(`document.elementFromPoint(${unfilled.near.x}, ${unfilled.near.y})
    ?.closest('[data-slide-shape]')?.dataset.slideShape`), '6');
  await click(unfilled.near);
  await active(1, '6');
  await shot('pptx-016-unfilled-shape-real-stroke-hit');
  assert.equal((await rev()).cursor, layerRev.cursor + 1);
  for (const [label, fill] of [['撤销', originalFill], ['重做', nativeNoFill]]) {
    await click(await point('.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)'));
    await until(async () => JSON.stringify((await nativeUpper()).fill) === JSON.stringify(fill), label + ' the native fill');
    const { revision } = await rev();
    await until(() => evaluate(`${ui(page(1))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'paint the native revision after ' + label);
  }
  await saveDocument();
  await reopenSavedOffice(layers, page(1));
  assert.equal((await nativeUpper()).fill.kind, 'none');
  if (savedChecklistSamples) copyFileSync(join(project, layers), join(savedChecklistSamples, 'unfilled-layering-reopened.pptx'));
  await hit('edit the native overlapping drawings after reopening', '.document-mode[aria-label="编辑"]');
  await hit('show slideshow tools for the saved drawing file', '.document-ribbon [data-office-tab="show"]');
  await hit('present the shape without fill', '.document-ribbon button[aria-label="从头放映"]');
  const stageDrawing = '.office-slideshow[open] .office-slideshow-viewport [data-presentation-shape="6"]';
  await until(() => visible(stageDrawing), 'render the saved upper rectangle on the stage');
  assert.equal(await evaluate(`getComputedStyle(${ui(stageDrawing + ' > svg > path')}).fill`), 'none');
  assert.equal(await visible(stageDrawing + ' .office-slide-stroke-hit'), false);
  await hit('return from the saved overlapping slide', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'native-shape-hit-proof.json'),
    JSON.stringify(unfilled, null, 2) + '\n');
  passed('PPTX-024 painted overlap, selection pane and no-fill stroke');

  await toggleMax(false);
  await open(groups);
  const groupRev = await rev();
  const outside = shape(1, '43'), inner = shape(1, '54'), child = shape(1, '77');
  const childPoint = () => point(child, '[data-slide-text-offset], button');
  for (const [id, selector] of [['43', outside], ['54', inner], ['77', child]]) {
    const at = await childPoint();
    await move(at);
    await hover(1, id);
    await click(await childPoint());
    await active(1, id);
    await focused(selector);
  }
  const groupOutlines = [await outline(outside), await outline(inner), await outline(child)];
  assert.deepEqual(groupOutlines.map(value => value[0]), ['dashed', 'dashed', 'solid']);
  assert.equal(await visible(outside + ' > .office-slide-resize-handles'), false);
  assert.equal(await visible(inner + ' > .office-slide-resize-handles'), false);
  assert.equal(await visible(child + ' > .office-slide-resize-handles'), true);
  await shot('pptx-ui-004-nested-group-frame-and-child-handles');
  await click(await point('.document-ribbon [role=tab][aria-label="视图"]'));
  await click(await point('.document-ribbon button[aria-label="选择窗格"]'));
  const objectRow = id => inspector + ' [data-slide-object="' + id + '"]';
  assert.deepEqual(await evaluate(`['43','54','77'].map(id => {
    const row = document.querySelector(${JSON.stringify(inspector)} + ' [data-slide-object="' + id + '"]');
    return [row.style.paddingInlineStart, row.querySelector('.office-nav-item').getAttribute('aria-pressed')];
  })`), [['0px', 'false'], ['10px', 'false'], ['20px', 'true']]);
  await click(await point(inspector + ' button[aria-label="关闭窗格"]'));
  assert.equal(await visible(objectRow('77')), false);
  const zoom = '.slide-status-tools:not([hidden]) input[data-zoom]';
  await click(await point(zoom));
  await focused(zoom);
  await active(1, '77');
  const inactiveOutline = await outline(child);
  assert.notEqual(inactiveOutline[2], groupOutlines[2][2], 'the child outline shows inactive canvas focus');
  const focusChild = await point(child, '[data-slide-text-offset], button');
  await click(focusChild);
  await focused(child);
  await until(() => visible(quick), 'show the object tools over the nested selection');
  await esc();
  await active(1, '77');
  await until(async () => !await visible(quick), 'close the object tools before leaving the child selection');
  for (const [id, selector] of [['54', inner], ['43', outside]]) {
    await esc();
    await active(1, id);
    await focused(selector);
  }
  await esc();
  await active(1);
  await focused(page(1));
  await click(await point(child, '[data-slide-text-offset], button'));
  await active(1, '43');
  await click(await blank(1));
  await active(1);
  assert.deepEqual(await rev(), groupRev);

  await toggleMax(false);
  await open(tables);
  const tableRev = await rev();
  const table = shape(1, '5');
  const first = table + ' [data-slide-cell="5:cell:0:0"]';
  const second = table + ' [data-slide-cell="5:cell:0:1"]';
  await move(await point(first));
  await hover(1, '5');
  await evaluate(`(() => {
    const changes = [];
    window.pptxHoverChanges = changes;
    window.pptxHoverWatch = new MutationObserver(records => changes.push(...records));
    window.pptxHoverWatch.observe(${ui(page(1))}, { attributes: true, subtree: true, attributeFilter: ['data-slide-hover'] });
  })()`);
  await move(await point(second));
  await settle();
  await hover(1, '5');
  assert.equal(await evaluate('window.pptxHoverChanges.length'), 0, 'moving between child cells keeps the same hover owner');
  await evaluate('window.pptxHoverWatch.disconnect()');
  const textRun = first + ' [data-slide-text-offset]';
  await click(await point(textRun));
  await active(1, '5');
  await until(() => visible(first + '[data-slide-inline-editor]'), 'click a rendered table glyph to enter cell editing');
  await focused(first);
  await esc();
  await until(async () => !await visible(first + '[data-slide-inline-editor]'), 'escape from cell text into cell selection');
  assert.equal(await evaluate(`${ui(first)}.getAttribute('aria-selected')`), 'true');
  await focused(first);
  await esc();
  await active(1, '5');
  await focused(table);
  assert.equal(await evaluate(`${ui(first)}.hasAttribute('aria-selected')`), false);
  await esc();
  await active(1);
  await focused(page(1));
  await click(await point(textRun));
  await esc();
  await click(await point(nav(2)));
  await until(() => visible(page(2) + ' [data-slide-shape]'), 'move to the next slide while a cell is selected');
  assert.equal(await evaluate(`Boolean(document.querySelector('.document-body [data-slide-cell][aria-selected="true"], .document-body .office-active-object[data-slide-shape]'))`), false);
  await click(await point(nav(3)), 1, 8);
  await until(async () => await visible(nav(2) + '[aria-pressed=true]') && await visible(nav(3) + '[aria-pressed=true]'), 'select the thumbnail range with Shift');
  await focused(nav(3));
  await esc();
  assert.equal(await visible(nav(2) + '[aria-pressed=true]'), false);
  assert.equal(await visible(nav(3) + '[aria-pressed=true][aria-current=page]'), true);
  await focused(nav(3));
  assert.deepEqual(await rev(), tableRev);
  const tableBeforeReading = await projection();
  await click(await point('.document-mode[aria-label="只读"]'));
  await until(() => visible('.document-reading-controls:not([hidden])'), 'leave editing with no active selection decoration');
  assert.equal(await evaluate(`Boolean(document.querySelector('.document-body [data-slide-hover], .document-body .office-active-object[data-slide-shape], .office-slide-quick-tools'))`), false);
  assert.deepEqual(await rev(), { ...tableRev, revision: tableRev.revision + 1 });
  assert.deepEqual(await projection(), tableBeforeReading);

  await toggleMax(false);
  await open(text);
  const textRev = await rev();
  const textShape = shape(1, '4');
  const intakeGlyph = () => until(() => evaluate(`(() => {
    const spans = ${ui(textShape)}.querySelectorAll('[data-slide-text-offset]');
    const span = [...spans].find(node => node.textContent.includes('Intake'));
    if (!span) return;
    const walker = document.createTreeWalker(span, NodeFilter.SHOW_TEXT);
    for (let text = walker.nextNode(); text; text = walker.nextNode()) {
      const index = text.data.indexOf('Intake');
      if (index < 0) continue;
      const range = document.createRange();
      range.setStart(text, index + 1);
      range.setEnd(text, index + 3);
      const { x, y, width, height } = range.getBoundingClientRect();
      const at = { x: x + width / 2, y: y + height / 2 };
      if (span.contains(document.elementFromPoint(at.x, at.y))) return at;
    }
  })()`), 'find an actual glyph inside the word Intake');
  await click(await intakeGlyph());
  await focused(editor(textShape));
  const glyph = await intakeGlyph();
  assert.equal(await evaluate(`getComputedStyle(document.elementFromPoint(${glyph.x}, ${glyph.y})).cursor`), 'text');
  await click(glyph);
  await click(glyph, 2);
  const selectedWord = await until(() => evaluate('window.getSelection()?.toString()'), 'select a whole word with two real clicks in the editor');
  assert.equal(selectedWord, 'Intake');
  await shot('pptx-ui-006-double-click-word-selection');
  const selectedPoint = await intakeGlyph();
  await down(selectedPoint,1,0,'right');
  await up(selectedPoint,1,0,'right');
  const wordMenu = '#overlays .menu[role=menu]';
  await until(()=>visible(wordMenu+' [aria-label="清除文字格式"]'), 'U-R19 selected text context');
  assert.ok(await visible(quick));
  const menuSelection = await evaluate('window.getSelection().toString()');
  assert.equal(menuSelection,selectedWord);
  await esc();
  await until(async()=>!await visible(wordMenu),'U-R19 Esc dismisses only the topmost popover');
  await focused(editor(textShape));
  assert.equal(await evaluate('window.getSelection().toString()'),selectedWord);
  assert.deepEqual(await rev(),textRev);
  passed('U-R19 selected word, context menu, restore caret and selection');
  await click(await intakeGlyph());
  await until(()=>evaluate('window.getSelection()?.isCollapsed'), 'place a caret before selecting again');
  await settle();
  await click(await intakeGlyph(),2);
  await until(()=>evaluate('window.getSelection()?.toString() === "Intake"'),'select the same word again after a caret change');
  await until(() => visible(quick), 'show the floating format tools for the selected word');
  await esc();
  await until(async () => !await visible(quick), 'close the floating tools before leaving text editing');
  await focused(editor(textShape));
  assert.equal(await evaluate('window.getSelection().toString()'), selectedWord);
  await esc();
  await until(async () => !await visible(editor(textShape)), 'escape text editing while retaining the object');
  assert.equal(await visible(quick), false);
  await active(1, '4');
  await focused(textShape);
  assert.deepEqual(await rev(), textRev);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'canvas-interaction-proof.json'),
    JSON.stringify({ darkHover, lightHover, groupOutlines, inactiveOutline, selectedWord, menuSelection, layerRev, groupRev, tableRev, textRev }, null, 2) + '\n');
  passed('PPTX-UI-003', 'PPTX-UI-004', 'PPTX-UI-006', 'PPTX-017', 'PPTX-030');

  const tab = id => '.document-ribbon [data-office-tab="' + id + '"]';
  const bold = '.document-ribbon button[data-slide-character-control][aria-label="加粗"]';
  const font = slideFormatInput('字体');
  const size = slideFormatInput('字号');
  const nonGlyph = '[data-slide-text-offset], button, video, audio';
  const selectShape = async (index, id, modifiers = 0) => click(
    await point(shape(index, id), modifiers ? 'button, video, audio' : nonGlyph), 1, modifiers);
  const expectTabs = (...ids) => until(() => evaluate(`JSON.stringify(
    [...document.querySelectorAll('.document-ribbon .office-context-tab')].map(tab => tab.dataset.officeTab)
  ) === ${JSON.stringify(JSON.stringify(ids))}`), 'show contextual tabs for the current native drawing: ' + ids.join(', '));
  await click(await point(tab('home')));
  const envelope = page(1) + ' .office-slide-selection-frame';
  const checkSelectionFrame = async id => {
    await until(async () => await visible(shape(1, id) + '[data-slide-primary]') && await visible(envelope),
      'identify the primary drawing and selection frame');
    const measured = await evaluate(`(() => {
      const frame = ${ui(envelope)}.getBoundingClientRect();
      const boxes = [...${ui(page(1))}.querySelectorAll('.office-active-object[data-slide-shape]')].map(node => node.getBoundingClientRect());
      return { frame: [frame.left, frame.top, frame.right, frame.bottom],
        drawingUnion: [Math.min(...boxes.map(box => box.left)), Math.min(...boxes.map(box => box.top)),
          Math.max(...boxes.map(box => box.right)), Math.max(...boxes.map(box => box.bottom))] };
    })()`);
    assert.ok(measured.frame.every((value, index) => Math.abs(value - measured.drawingUnion[index]) < .65), JSON.stringify(measured));
    return measured;
  };
  await selectShape(1, '2', 8);
  await active(1, '2', '4');
  const firstFrame = await checkSelectionFrame('2');
  await until(() => evaluate(`${ui(bold)}?.getAttribute('aria-pressed') === 'mixed'`), 'show mixed emphasis for a regular and bold shape');
  await expectTabs('shape');
  await shot('pptx-ui-013-mixed-character-format');
  await click(await point(tab('shape')));
  assert.equal(await visible('.document-ribbon [data-office-command-id="Position and size"]'), false);
  await click(await point(tab('home')));
  await selectShape(1, '2', process.platform === 'darwin' ? 4 : 2);
  await active(1, '4');
  await focused(shape(1, '4'));
  assert.equal(await visible(envelope), false);
  await selectShape(1, '5', 8);
  await active(1, '4', '5');
  const secondFrame = await checkSelectionFrame('5');
  await selectShape(1, '5');
  await active(1, '5');
  assert.equal(await visible(envelope), false);
  await selectShape(1, '4', 8);
  await active(1, '4', '5');
  const lastFrame = await checkSelectionFrame('4');
  assert.deepEqual(await rev(), textRev);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'shape-selection-proof.json'),
    JSON.stringify({ firstFrame, secondFrame, lastFrame }, null, 2) + '\n');
  passed('PPTX-022 selected members, primary drawing, shared bounds, additive and ordinary clicks');
  const shared = await until(() => evaluate(`(() => {
    const bold = ${ui(bold)}, font = ${ui(font)}, size = ${ui(size)};
    if (bold?.getAttribute('aria-pressed') === 'true' && !bold.disabled && font?.value === 'Arial'
      && size?.placeholder === '混合' && size.value === '') {
      return { bold: bold.getAttribute('aria-pressed'), font: font.value, size: size.placeholder };
    }
  })()`), 'show the common typeface and emphasis with differing point sizes');
  const shapeText = async () => {
    const slide = (await projection()).slides[0];
    return {
      master: slide.master?.partPath, layout: slide.layout?.partPath,
      text: ['4', '5'].map(id => {
        const drawing = slide.elements.find(element => element.id === id);
        return [drawing.text, Boolean(drawing.textBody.paragraphs[0].runs[0].bold), drawing.bounds];
      }),
    };
  };
  const before = await shapeText();
  await click(await point(bold));
  const after = await until(async () => {
    const result = await shapeText();
    return result.text.every(entry => entry[1] === false) && result;
  }, 'apply the common character command to both native text objects');
  assert.deepEqual(after, { ...before, text: before.text.map(([text, , bounds]) => [text, false, bounds]) });
  assert.equal((await rev()).cursor, textRev.cursor + 1);
  for (const [label, expected] of [['撤销', before], ['重做', after]]) {
    await click(await point('.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)'));
    await until(async () => JSON.stringify(await shapeText()) === JSON.stringify(expected), label + ' both native font changes together');
    await active(1, '4', '5');
  }
  await saveDocument();
  await reopenSavedOffice(text, page(1));
  assert.deepEqual(await shapeText(), after);
  if (savedChecklistSamples) copyFileSync(join(project, text), join(savedChecklistSamples, 'context-ribbon-reopened.pptx'));
  await hit('edit the reopened native presentation', '.document-mode[aria-label="编辑"]');
  await hit('open the slide show tab', tab('show'));
  await hit('play the saved slide', '.document-ribbon button[aria-label="从头放映"]');
  const paint = '[data-presentation-shape="4"] .slide-text-box span';
  const shown = await until(() => evaluate(`(() => {
    const stage = document.querySelector('.office-slideshow[open] .office-slideshow-viewport');
    const first = stage?.querySelector(${JSON.stringify(paint)});
    const second = stage?.querySelector('[data-presentation-shape="5"] .slide-text-box span');
    if (first?.getClientRects().length && second?.getClientRects().length) {
      return [first, second].map(node => [node.textContent, getComputedStyle(node).fontWeight]);
    }
  })()`), 'get the changed font weights on the actual stage');
  assert.deepEqual(shown, after.text.map(([text]) => [text, '400']));
  await shot('pptx-ui-013-shared-typography-reopened-stage');
  await hit('close actual slide show', '.office-slideshow[open] button[aria-label="关闭"]');

  await toggleMax(false);
  await open(tables);
  await selectShape(1, '5');
  await expectTabs('shape', 'table', 'table-style');
  await click(await point(tab('table')));
  await click(await point(nav(2)));
  await click(await point(nav(3)));
  await expectTabs();
  await until(() => visible(nav(3) + '[aria-current=page]'), 'keep the most recent slide after two page changes');
  await click(await point(nav(1)));
  await selectShape(1, '5');
  await expectTabs('shape', 'table', 'table-style');
  await click(await point(tab('table')));
  const tableDocument = await activeDocument();
  const [tableSlide, chartSlide] = (await projection()).slides;
  const recolor = (revision, slideId, color) => host.runtime.dispatch('document.command', {
    id: tableDocument, revision, command: { kind: 'presentation.setSlideBackground', slideId, background: { kind: 'solid', color } },
  });
  await evaluate(`(() => {
    const fetch = window.fetch;
    const probe = window.pptxRibbonProbe = { requested: false, restore() { window.fetch = fetch } };
    window.fetch = async (url, init) => {
      const payload = url === '/api/action' && typeof init?.body === 'string' && JSON.parse(init.body);
      if (probe.requested || payload?.action !== 'document.preview' || payload.args?.id !== ${JSON.stringify(tableDocument)}
          || payload.args?.view !== 'workbench') return fetch(url, init);
      probe.requested = true;
      const response = await fetch(url, init);
      probe.revision = (await response.clone().json()).result.document.revision;
      return new Promise(resolve => { probe.release = () => resolve(response) });
    };
  })()`);
  let lateContext;
  try {
    const firstEdit = await recolor((await rev()).revision, tableSlide.id, '#F7EADB');
    const delayed = await until(() => evaluate('window.pptxRibbonProbe.release && window.pptxRibbonProbe.revision'),
      'hold the actual new workbench response while the table context is active');
    assert.equal(delayed, firstEdit.revision);
    await click(await point(nav(2)));
    await selectShape(2, '5');
    await expectTabs('shape', 'chart');
    await click(await point(tab('chart')));
    const secondEdit = await recolor(firstEdit.revision, chartSlide.id, '#EBF3E8');
    await evaluate('window.pptxRibbonProbe.release()');
    await until(() => evaluate(`${ui(page(2))}?.dataset.documentRevision === ${JSON.stringify(String(secondEdit.revision))}`),
      'paint the latest model on the chart slide after releasing the older table response');
    await active(2, '5');
    await expectTabs('shape', 'chart');
    await until(() => visible(tab('chart') + '[aria-selected=true]'), 'retain the chart tab selected during the pending table response');
    assert.equal(await evaluate(`getComputedStyle(${ui(page(2))}).backgroundColor`), 'rgb(235, 243, 232)');
    await shot('pptx-ui-013-chart-context-after-late-table-response');
    lateContext = { delayed, painted: secondEdit.revision, slideId: chartSlide.id, selectedShape: '5', activeTab: 'chart' };
  } finally {
    await evaluate('window.pptxRibbonProbe.release?.(); window.pptxRibbonProbe.restore()');
  }
  await click(await point(nav(1)));
  await active(1, '5');
  await expectTabs('shape', 'table', 'table-style');
  await until(() => visible(tab('home') + '[aria-selected=true]'), 'return the ribbon to Home after leaving the chart slide');

  await toggleMax(false);
  await open(pictures);
  await selectShape(1, '5');
  await expectTabs('shape', 'picture');
  await click(await point(tab('picture')));
  await click(await point(shape(1, '2') + ' [data-slide-text-offset]'));
  await expectTabs('shape', 'text');

  await toggleMax(false);
  await open(media);
  await hit('select the native video drawing', shape(1, '90'));
  await expectTabs('shape', 'picture', 'media');
  await click(await point(tab('media')));
  await click(await point(shape(1, '6') + ' [data-slide-text-offset]'));
  await expectTabs('shape', 'text');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'context-ribbon-proof.json'),
    JSON.stringify({ shared, before, after, shown, lateContext }, null, 2) + '\n');
  passed('PPTX-UI-013 object contexts and shared and mixed character properties');
  await toggleMax(false);
}
