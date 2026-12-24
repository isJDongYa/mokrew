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
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';

const groups = 'pptx-27-decorative-reading-order-and-group-layers.pptx';
const names = 'pptx-18-canvas-geometry-and-groups.pptx';
const layers = 'pptx-02-shapes-groups-and-layering.pptx';
const profiles = 'pptx-43-native-contours-and-fills.pptx';
const lockedTable = 'regressions/xsd-declarations/pptx-v004-44-native-table-conflicting-borders.pptx';
export const pptxSelectionPaneFixtures = [groups];
export const pptxSmallObjectsFixtures = [layers];
export const pptxSelectionRenameFixtures = [names];
export const pptxSelectionReorderFixtures = [layers, groups];
export const pptxMarqueeFixtures = [profiles, groups, names, lockedTable];
const pane = '.office-properties:not([hidden])';
const list = pane + ' .office-slide-selection-list';
const canvas = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const show = '.office-slideshow[open]';
const button = label => `button[aria-label=${JSON.stringify(label)}]`;
const tab = label => `${ribbon} [role=tab][aria-label=${JSON.stringify(label)}]`;
const object = id => `${canvas} [data-slide-shape="${id}"]`;
const row = id => `${list} [data-slide-object="${id}"]`;
const choice = id => `${row(id)} .office-nav-item`;
const disclosure = id => `${row(id)} .office-slide-object-disclosure`;
const editor = id => `${row(id)} input[aria-label="对象名称"]`;

function driver(context) {
  const { activeDocument, call, evaluate, hit, host, mousePoint, ui, until } = context;
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const slide = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation.slides[0];
  const drawing = async id => (await slide()).elements.find(shape => shape.id === id);
  const at = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const wait = (selector, message) => until(() => at(selector), message);
  const painted = async () => {
    const revision = String((await state()).revision);
    await until(() => evaluate(`${ui(canvas)}?.dataset.documentRevision === ${JSON.stringify(revision)}`), 'paint the authoritative PPTX revision');
  };
  const key = async (key, code, options = {}) => {
    const fields = { key, code: key.length === 1 ? 'Key' + key.toUpperCase() : key,
      windowsVirtualKeyCode: code, modifiers: (options.shortcut ? process.platform === 'darwin' ? 4 : 2 : 0) | (options.shift ? 8 : 0) };
    await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...fields, ...(options.command ? { commands: [options.command] } : {}) });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...fields });
  };
  const click = async (at, modifiers = 0, clickCount = 1) => {
    const point = typeof at === 'string' ? await mousePoint(at) : at;
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', x: point.x, y: point.y, button: 'left', buttons: 1, modifiers, clickCount });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: point.x, y: point.y, button: 'left', modifiers, clickCount });
  };
  const openPane = async () => {
    const edit = '.document-mode[aria-label="编辑"]';
    if (await at(edit)) await hit('enter the native PPTX editor', edit);
    await wait('.document-mode[aria-label="只读"]:not([aria-busy])', 'finish entering the editor');
    await painted();
    if (!await at(list)) {
      await hit('open the View ribbon', tab('视图'));
      await hit('open the selection pane', ribbon + ' ' + button('选择窗格'));
      await wait(list, 'mount the selection pane for the actual slide');
    }
  };
  const present = async () => {
    await hit('show the playback ribbon', tab('放映'));
    await hit('start the actual slideshow from here', ribbon + ' ' + button('从当前页放映'));
    await wait(show + ' .slide-surface', 'mount the saved native stage');
  };
  return { state, slide, drawing, at, wait, painted, key, click, openPane, present };
}

function verifyChangedSlide(source, saved) {
  const a = unzipSync(source);
  const b = unzipSync(saved);
  assert.deepEqual(Object.keys(b).sort(), Object.keys(a).sort());
  assert.deepEqual(Object.keys(a).filter(part => !Buffer.from(a[part]).equals(Buffer.from(b[part]))), ['ppt/slides/slide1.xml']);
}

export async function checkPptxSmallObjectsDesktop(context) {
  const { call, evaluate, hit, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { state, slide, drawing, wait, painted, key, click, openPane, present } = driver(context);
  const { box, deck, nextFrame } = pptxGuideDesktopDriver(context);
  const zoom = '.slide-status-tools input[data-zoom]';
  const fit = '.slide-status-tools ' + button('适应整页');
  const upper = object('6');
  const lower = object('5');
  const active = async id => {
    await wait(object(id) + '.office-active-object', 'select native drawing ' + id);
    assert.deepEqual(await evaluate(`[...document.querySelectorAll(${JSON.stringify(canvas + ' [data-slide-shape].office-active-object')})]
      .map(node => node.dataset.slideShape)`), [id]);
  };
  const hitId = point => evaluate(`document.elementFromPoint(${point.x}, ${point.y})?.closest('[data-slide-shape]')?.dataset.slideShape`);
  const geometry = async (label, value, axis) => {
    const input = pane + ' .office-slide-geometry-fields input[aria-label=' + JSON.stringify(label) + ']';
    await click(input);
    await key('a', 65, { shortcut: true, command: 'SelectAll' });
    await call('Input.insertText', { text: String(value) });
    await key('Enter', 13);
    await until(async () => (await drawing('6')).bounds[axis] === value * 12_700, 'commit ' + label);
    await painted();
    await nextFrame();
  };
  const grips = () => evaluate(`[...${ui(upper)}.querySelectorAll(':scope > .office-slide-resize-handles > button')]
    .map(node => ({ direction: node.dataset.direction, visible: getComputedStyle(node).visibility === 'visible',
      width: node.getBoundingClientRect().width }))`);

  await resize(1640, 980);
  await context.openOffice(layers, canvas);
  await openPane();
  await hit('fit the saved paper in the canvas', fit);
  const file = join(project, layers);
  const original = readFileSync(file);
  const originalLayout = (await slide()).layout.partPath;
  const selected = await state();
  await click(choice('5'));
  const cycle = [];
  for (const [name, code, id] of [['ArrowUp', 38, '6'], ['Home', 36, '8'], ['ArrowUp', 38, '9'],
    ['ArrowDown', 40, '8'], ['End', 35, '9'], ['ArrowDown', 40, '8'], ['ArrowDown', 40, '7'], ['ArrowDown', 40, '6']]) {
    await key(name, code);
    await active(id);
    await until(() => evaluate(`document.activeElement === ${ui(choice(id))}`), 'keep focus on the cycled list row');
    cycle.push({ key: name, id });
  }
  assert.equal((await state()).revision, selected.revision);
  assert.equal((await state()).cursor, selected.cursor);
  await hit('open shape formatting', ribbon + ' [data-office-tab=shape]');
  await hit('remove the selected upper fill', ribbon + ' ' + button('无填充'));
  await until(async () => (await drawing('6')).fill.kind === 'none', 'write native no-fill');
  await painted();
  await nextFrame();
  const front = await box(upper), behind = await box(lower);
  const overlap = { x: (front.left + behind.right) / 2, y: (front.top + behind.bottom) / 2 };
  await click(choice('5'));
  assert.equal(await hitId(overlap), '5');
  await click(overlap);
  await active('5');
  await click(choice('6'));
  await active('6');
  await hit('open the View ribbon for geometry controls', tab('视图'));
  await hit('open the native properties pane', ribbon + ' ' + button('属性窗格'));
  await geometry('宽（pt）', 8, 'width');
  await geometry('高（pt）', 8, 'height');
  await valueOf(zoom, '10%');
  await nextFrame();
  const tiny = await box(upper);
  const hidden = await grips();
  assert.ok(tiny.width > 0 && tiny.width < 2 && tiny.height < 2, JSON.stringify(tiny));
  assert.equal(hidden.length, 8);
  assert.ok(hidden.every(grip => !grip.visible));
  const unrelated = { x: tiny.left - 12, y: tiny.top + 5 };
  assert.equal(await hitId(unrelated), '5');
  await click(unrelated);
  await active('5');
  await openPane();
  await click(choice('6'));
  await active('6');
  await shot('pptx-032-tiny-drawing-reached-from-the-selection-pane');

  await valueOf(zoom, '160%');
  await nextFrame();
  const crowded = await grips();
  assert.deepEqual(crowded.filter(grip => grip.visible).map(grip => grip.direction), ['nw', 'ne', 'se', 'sw']);
  await valueOf(zoom, '400%');
  await nextFrame();
  const restored = await grips();
  assert.equal(restored.length, 8);
  assert.ok(restored.every(grip => grip.visible && Math.abs(grip.width - 16) < .25), JSON.stringify(restored));
  await hit('fit before moving the native drawing beyond the paper', fit);
  await hit('open the native properties pane again', ribbon + ' ' + button('属性窗格'));
  const initialBounds = (await drawing('6')).bounds;
  const paperWidth = (await deck()).slideSize.width / 12_700;
  const beforeEdge = await state();
  await geometry('左（pt）', paperWidth - 3, 'x');
  const clippedBounds = (await drawing('6')).bounds;
  assert.equal((await state()).cursor, beforeEdge.cursor + 1);
  for (const [label, expected] of [['撤销', initialBounds], ['重做', clippedBounds]]) {
    await hit(label + ' moving the drawing to the paper edge', '.office-quick-actions ' + button(label) + ':not(:disabled)');
    await until(async () => JSON.stringify((await drawing('6')).bounds) === JSON.stringify(expected), label + ' the paper-edge position');
    await painted();
  }
  await openPane();
  await click(choice('5'));
  await key('ArrowUp', 38);
  await active('6');
  assert.equal((await drawing('6')).bounds.x + clippedBounds.width - paperWidth * 12_700, 5 * 12_700);
  await saveDocument();
  verifyChangedSlide(original, readFileSync(file));
  await reopenSavedOffice(layers, canvas);
  await openPane();
  await click(choice('6'));
  await active('6');
  assert.deepEqual((await drawing('6')).bounds, clippedBounds);
  assert.equal((await drawing('6')).fill.kind, 'none');
  assert.equal((await slide()).layout.partPath, originalLayout);
  await present();
  const stagePaper = show + ' .office-slideshow-viewport .slide-surface';
  const stageObject = stagePaper + ' [data-presentation-shape="6"]';
  await wait(stageObject, 'render the reopened tiny shape at the edge of the audience paper');
  const stageClip = await evaluate(`(() => {
    const slide = ${ui(stagePaper)}, node = ${ui(stageObject)};
    const paper = slide.getBoundingClientRect(), drawing = node.getBoundingClientRect();
    return { paper: paper.right, left: drawing.left, right: drawing.right,
      overflow: getComputedStyle(slide).overflowX, fill: getComputedStyle(node.querySelector('svg path')).fill,
      outsideHit: node.contains(document.elementFromPoint((paper.right + drawing.right) / 2, drawing.top + drawing.height / 2)) };
  })()`);
  assert.ok(stageClip.left < stageClip.paper && stageClip.right > stageClip.paper, JSON.stringify(stageClip));
  assert.equal(stageClip.overflow, 'hidden');
  assert.equal(stageClip.fill, 'none');
  assert.equal(stageClip.outsideHit, false);
  await shot('pptx-032-reopened-audience-trims-the-paper-edge');
  await key('Escape', 27);
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-032-small-and-clipped-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-032-small-and-clipped-proof.json'), JSON.stringify({
      cycle, tiny, hidden, crowded, restored, clippedBounds, stageClip, originalLayout,
    }, null, 2) + '\n');
  }
  passed('PPTX-032 transparent, tiny and clipped objects reached by keyboard cycling');
}

export async function checkPptxSelectionReorderDesktop(context) {
  const { call, cdpEvent, evaluate, hit, mousePoint, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const { state, slide, wait, painted, key, click, openPane, present } = driver(context);
  const ids = items => items.map(item => item.id);
  const nativeOrder = async parent => ids(parent ? (await slide()).elements.find(item => item.id === '43')
    .children.find(item => item.id === parent).children : (await slide()).elements);
  const panelOrder = parent => evaluate(`[...${ui(parent ? row(parent) + ' + .office-slide-object-children' : list)}.children]
    .flatMap(node => node.dataset.slideObject || [])`);
  const stageOrder = parent => evaluate(`[...${ui(show + (parent ? ` [data-presentation-shape="${parent}"]` : ' .slide-surface'))}.children]
    .flatMap(node => node.dataset.presentationShape || [])`);
  const selected = () => evaluate(`[...${ui(list)}.querySelectorAll('.office-nav-item[aria-pressed="true"]')]
    .map(node => node.closest('[data-slide-object]').dataset.slideObject)`);
  const undo = () => hit('undo the native layer edit', '.office-quick-actions ' + button('撤销') + ':not(:disabled)');
  const redo = () => hit('redo the native layer edit', '.office-quick-actions ' + button('重做') + ':not(:disabled)');
  const order = async (expected, parent) => {
    await until(async () => (await nativeOrder(parent)).join() === expected.join()
      && (await panelOrder(parent)).join() === expected.toReversed().join(),
      'show the same native and panel order for ' + (parent ?? 'the slide') + ' ' + expected.join(','));
  };
  const marker = '[data-slide-object-drop]';
  const lineStyle = selector => evaluate(`(() => {
    const style = getComputedStyle(${ui(selector)}, '::after');
    return { height: style.height, inset: style.insetInlineStart, color: style.backgroundColor };
  })()`);
  async function drag(from, to, side, markerSelector, preview) {
    const source = await mousePoint(choice(from) + '[draggable=true]');
    const destination = await evaluate(`(() => {
      const item = ${ui(row(to))}, box = item.getBoundingClientRect();
      const x = box.left + box.width * .46, y = box.top + box.height * ${side === 'before' ? .22 : .78};
      if (!item.contains(document.elementFromPoint(x, y))) throw new Error('Obscured layer drop row ' + item.dataset.slideObject);
      return { x, y };
    })()`);
    await call('Input.setInterceptDrags', { enabled: true });
    let data, dropped = false;
    try {
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...source });
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...source, button: 'left', buttons: 1, clickCount: 1 });
      const [native] = await Promise.all([cdpEvent('Input.dragIntercepted'), call('Input.dispatchMouseEvent', {
        type: 'mouseMoved', x: source.x + 9, y: source.y + 7, button: 'left', buttons: 1,
      })]);
      data = native.data;
      assert.ok(data.items.some(item => item.mimeType === 'application/x-mokrew-pptx-object' && item.data === from));
      await call('Input.dispatchDragEvent', { type: 'dragEnter', ...destination, data });
      await call('Input.dispatchDragEvent', { type: 'dragOver', ...destination, data });
      if (markerSelector) {
        await wait(markerSelector, 'draw the insertion line on the actual target side');
        assert.equal((await lineStyle(markerSelector)).height, '2px');
      } else {
        assert.equal(await evaluate(`Boolean(${ui(list + ' ' + marker)})`), false);
      }
      if (preview) await preview();
      await call('Input.dispatchDragEvent', { type: 'drop', ...destination, data });
      dropped = true;
    } finally {
      if (data && !dropped) await call('Input.dispatchDragEvent', { type: 'dragCancel', ...destination, data });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...destination, button: 'left', clickCount: 1 });
      await call('Input.setInterceptDrags', { enabled: false });
    }
    await until(() => evaluate(`!${ui(list + ' ' + marker)} && !${ui('[data-slide-object-dragging]')}`), 'remove the drag indicator');
  }
  const overlap = () => evaluate(`(() => {
    const box = ${ui(canvas)}.getBoundingClientRect();
    const x = box.left + box.width * ${3_820_000 / 12_192_000}, y = box.top + box.height * ${4_200_000 / 6_858_000};
    return { x, y, id: document.elementFromPoint(x, y)?.closest('[data-slide-shape]')?.dataset.slideShape };
  })()`);

  await resize(1640, 980);
  await openOffice(layers, canvas);
  await openPane();
  await switchDesktopTheme(context, '深色', 'dark');
  const rootFile = join(project, layers);
  const rootSource = readFileSync(rootFile);
  const originalRoot = ['9', '2', '3', '4', '5', '6', '7', '8'];
  const rootLayout = (await slide()).layout.partPath;
  await order(originalRoot);
  assert.equal((await overlap()).id, '6');
  await click(choice('5'));
  await hit('activate object formatting', ribbon + ' [data-office-tab=shape]');
  const ribbonLayers = [
    ['上移一层', ['9', '2', '3', '4', '6', '5', '7', '8'], '5'],
    ['下移一层', ['9', '2', '3', '5', '4', '6', '7', '8'], '6'],
    ['置于底层', ['5', '9', '2', '3', '4', '6', '7', '8'], '6'],
    ['置于顶层', ['9', '2', '3', '4', '6', '7', '8', '5'], '5'],
  ];
  for (const [caption, expected, front] of ribbonLayers) {
    await hit('open the native object layer menu', ribbon + ' ' + button('图层顺序'));
    await hit(caption, '[role=menuitem][aria-label=' + JSON.stringify(caption) + ']');
    await order(expected);
    await painted();
    assert.equal((await overlap()).id, front);
    assert.deepEqual(await selected(), ['5']);
    await undo();
    await order(originalRoot);
  }
  const beforeDrag = await state();
  const raised = ribbonLayers.at(-1)[1];
  const topLine = row('8') + '[data-slide-object-drop="before"]';
  let darkLine;
  await drag('5', '8', 'before', topLine, async () => {
    assert.equal((await state()).revision, beforeDrag.revision);
    await order(originalRoot);
    darkLine = await lineStyle(topLine);
    assert.equal(darkLine.inset, '0px');
    await shot('pptx-028-root-layer-insertion-line');
  });
  await order(raised);
  await painted();
  assert.equal((await state()).cursor, beforeDrag.cursor + 1);
  assert.equal((await overlap()).id, '5');
  await click(await overlap());
  assert.deepEqual(await selected(), ['5']);
  await undo();
  await order(originalRoot);
  await painted();
  assert.equal((await overlap()).id, '6');
  assert.deepEqual(await selected(), ['5']);
  await redo();
  await order(raised);
  await painted();
  assert.equal((await overlap()).id, '5');
  assert.deepEqual(await selected(), ['5']);
  assert.deepEqual(readFileSync(rootFile), rootSource);
  await saveDocument();
  verifyChangedSlide(rootSource, readFileSync(rootFile));
  await reopenSavedOffice(layers, canvas);
  await openPane();
  await order(raised);
  assert.equal((await overlap()).id, '5');
  assert.equal((await slide()).layout.partPath, rootLayout);
  await present();
  await wait(show + ' [data-presentation-shape="5"]', 'render the newly raised rectangle in the reopened slideshow');
  const rootPlayback = await stageOrder();
  assert.deepEqual(rootPlayback, raised);
  await shot('pptx-028-reopened-layer-playback');
  await key('Escape', 27);
  await toggleMax(false);

  await openOffice(groups, canvas);
  await openPane();
  const authoredPaint = () => evaluate(`({
    surface: getComputedStyle(${ui(canvas)}).backgroundColor,
    fills: [...${ui(canvas)}.querySelectorAll('.office-slide-geometry path')].map(node => getComputedStyle(node).fill),
  })`);
  const darkPage = await authoredPaint();
  assert.ok(darkPage.fills.length > 0);
  await switchDesktopTheme(context, '浅色', 'light');
  assert.deepEqual(await authoredPaint(), darkPage);
  const groupFile = join(project, groups);
  const groupSource = readFileSync(groupFile);
  const groupLayout = (await slide()).layout.partPath;
  const groupRoots = ids((await slide()).elements);
  await order(['77', '17'], '54');
  await click(choice('17'));
  const clean = await state();
  await drag('17', '99', 'before');
  await drag('43', '77', 'after');
  assert.equal((await state()).revision, clean.revision);
  assert.deepEqual(await selected(), ['17']);
  await order(groupRoots);
  await order(['77', '17'], '54');
  await drag('66', '43', 'after', row('43') + ' + .office-slide-object-children[data-slide-object-drop="after"]');
  await order(['29', '99', '66', '43', '22', '23', '59']);
  await undo();
  await order(groupRoots);
  const beforeNested = await state();
  const childLine = row('77') + '[data-slide-object-drop="after"]';
  let lightLine;
  await drag('17', '77', 'after', childLine, async () => {
    assert.equal((await state()).revision, beforeNested.revision);
    lightLine = await lineStyle(childLine);
    assert.equal(lightLine.inset, '20px');
    assert.notEqual(lightLine.color, darkLine.color);
    await shot('pptx-028-nested-layer-insertion-line');
  });
  await order(['17', '77'], '54');
  assert.deepEqual(await selected(), ['17']);
  await undo();
  await order(['77', '17'], '54');
  assert.deepEqual(await selected(), ['17']);
  await redo();
  await order(['17', '77'], '54');
  assert.deepEqual(await selected(), ['17']);
  assert.deepEqual(readFileSync(groupFile), groupSource);
  await saveDocument();
  verifyChangedSlide(groupSource, readFileSync(groupFile));
  await reopenSavedOffice(groups, canvas);
  await openPane();
  await order(groupRoots);
  await order(['17', '77'], '54');
  assert.equal((await slide()).layout.partPath, groupLayout);
  await present();
  await wait(show + ' [data-presentation-shape="77"]', 'render the actual nested group in the reopened slideshow');
  const nestedPlayback = await stageOrder('54');
  assert.deepEqual(nestedPlayback, ['17', '77']);
  await key('Escape', 27);

  if (savedChecklistSamples) {
    copyFileSync(rootFile, join(savedChecklistSamples, 'pptx-02-root-layer-drag-reopened.pptx'));
    copyFileSync(groupFile, join(savedChecklistSamples, 'pptx-27-child-layer-drag-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-028-layer-drag-proof.json'), JSON.stringify({
      ribbonLayers, originalRoot, rootPlayback, groupRoots, nestedPlayback, rootLayout, groupLayout, darkLine, lightLine,
      rejected: [{ from: '17', to: '99' }, { from: '43', to: '77' }],
    }, null, 2) + '\n');
  }
  passed('PPTX-028 native layer drop lines, group boundaries, overlap hits, retained selection, undo and redo, and reopened playback');
  await toggleMax(false);
}

export async function checkPptxSelectionPaneDesktop(context) {
  const { evaluate, hit, openOffice, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, ui, until } = context;
  const { state, slide, drawing, wait, at, painted, key, click, openPane, present } = driver(context);
  const file = join(project, groups);
  const source = readFileSync(file);
  const orders = () => evaluate(`({
    pane: Array.from(${ui(list)}.querySelectorAll('[data-slide-object]'), row => row.dataset.slideObject),
    canvas: Array.from(${ui(canvas)}.children).flatMap(node => node.dataset.slideTextObject?.startsWith('slide:')
      ? [node.dataset.slideTextObject.slice(6)] : []),
  })`);
  const rowsInOrder = ['59', '23', '22', '32', '84', '43', '54', '17', '77', '57', '40', '99', '29', '66'];
  const nativeInOrder = ['66', '29', '99', '43', '22', '23', '59'];
  const undo = () => hit('undo the native change', '.office-quick-actions ' + button('撤销') + ':not(:disabled)');
  const redo = () => hit('redo the native change', '.office-quick-actions ' + button('重做') + ':not(:disabled)');
  const waitOrder = expected => until(async () => (await orders()).canvas.join() === expected.join(), 'paint the new native order');
  const selection = () => evaluate(`Array.from(${ui(list)}.querySelectorAll('.office-nav-item[aria-pressed="true"]'), item =>
    item.closest('[data-slide-object]').dataset.slideObject).sort()`);
  const actualCanvasPoint = ids => until(() => evaluate(`(() => {
    for (const id of ${JSON.stringify(ids)}) {
      const node = ${ui(canvas)}?.querySelector('[data-slide-shape="' + id + '"]');
      const rect = node?.getBoundingClientRect();
      if (!rect?.width || !rect?.height) continue;
      for (const a of [.12, .85, .3, .7, .5, .05, .94]) for (const b of [.84, .15, .65, .35, .5, .05, .94]) {
        const x = rect.left + rect.width * a, y = rect.top + rect.height * b;
        const target = document.elementFromPoint(x, y);
        if (target?.closest('[data-slide-shape]') === node && !target.closest('[data-slide-text-offset], button, a')) return { x, y, id };
      }
    }
  })()`), 'find a real canvas hit on ' + ids.join(','));

  await resize(1640, 980);
  await openOffice(groups, canvas);
  await openPane();
  assert.deepEqual(await orders(), { pane: rowsInOrder, canvas: nativeInOrder });
  const groupTypeIcon = await evaluate(`${ui(choice('43') + ' .icon')}.style.getPropertyValue('--icon')`);
  assert.match(groupTypeIcon, /group\.svg/u);
  assert.equal(await evaluate(`${ui(choice('54'))}.getAttribute('aria-label')`), 'Gate key detail');
  assert.equal(await evaluate(`${ui(disclosure('43'))}.getAttribute('aria-expanded')`), 'true');
  const originalLayout = (await slide()).layout.partPath;
  await click(choice('66'));
  await hit('open the selected object formatting tab', ribbon + ' [data-office-tab=shape]');
  await hit('open native layer controls with the selection pane still open', ribbon + ' ' + button('图层顺序'));
  await hit('bring the selected original title to the front', '[role=menuitem][aria-label="置于顶层"]');
  await waitOrder([...nativeInOrder.slice(1), '66']);
  const raised = await orders();
  assert.deepEqual(raised.pane, ['66', ...rowsInOrder.slice(0, -1)]);
  assert.deepEqual(await selection(), ['66']);
  await undo();
  await waitOrder(nativeInOrder);
  assert.deepEqual((await orders()).pane, rowsInOrder);
  await redo();
  await waitOrder(raised.canvas);
  assert.deepEqual(await orders(), raised);
  await undo();
  await waitOrder(nativeInOrder);

  const beforeTree = await state();
  await click(disclosure('54'));
  assert.equal(await evaluate(`${ui(disclosure('54'))}.getAttribute('aria-expanded')`), 'false');
  assert.equal(await at(row('77')), false);
  await click(disclosure('43'));
  assert.equal(await at(row('54')), false);
  const leaf = await actualCanvasPoint(['77','17']);
  await click(leaf, 1);
  await wait(row(leaf.id), 'reveal the actual selected nested drawing');
  assert.equal(await evaluate(`${ui(disclosure('43'))}.getAttribute('aria-expanded')`), 'true');
  assert.equal(await evaluate(`${ui(disclosure('54'))}.getAttribute('aria-expanded')`), 'true');
  assert.deepEqual(await selection(), [leaf.id]);
  assert.equal((await state()).revision, beforeTree.revision);

  await resize(1480, 478);
  await until(() => evaluate(`${ui(pane)}.scrollHeight > ${ui(pane)}.clientHeight + 8`), 'make the actual list overflow in a short dock');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const canvasViewport = `${ui(canvas)}.closest('.document-body')`;
  const wheelPoint = await evaluate(`(() => {
    const rect = ${canvasViewport}.getBoundingClientRect();
    return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
  })()`);
  await context.call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...wheelPoint, deltaX: 0, deltaY: -1200 });
  await until(() => evaluate(`${canvasViewport}.scrollTop === 0`), 'return the scrollable slide canvas to the title');
  await evaluate(`${ui(pane)}.scrollTop = 0`);
  const visibleChoice = id => evaluate(`(() => {
    const pane = ${ui(pane)}, row = ${ui(row(id))};
    const header = pane.querySelector('.office-side-title').getBoundingClientRect();
    const area = pane.getBoundingClientRect(), item = row.getBoundingClientRect();
    return item.bottom <= area.bottom + 1 && item.top >= header.bottom - 1;
  })()`);
  assert.equal(await visibleChoice('66'), false);
  const titlePoint = await actualCanvasPoint(['66']);
  const canvasScroll = `[${canvasViewport}.scrollTop, ${canvasViewport}.scrollLeft]`;
  const beforeCanvasScroll = await evaluate(canvasScroll);
  await click(titlePoint);
  await until(() => visibleChoice('66'), 'scroll just the selection pane to the actual canvas selection');
  assert.deepEqual(await selection(), ['66']);
  const paneScroll = await evaluate(`${ui(pane)}.scrollTop`);
  assert.ok(paneScroll > 0);
  assert.deepEqual(await evaluate(canvasScroll), beforeCanvasScroll);
  await evaluate(`${ui(pane)}.scrollTop = 0`);
  await click(titlePoint);
  await until(() => visibleChoice('66'), 'reselecting the same canvas object reveals its row again');
  await shot('pptx-026-short-dock-canvas-reveal');
  await click(choice('29'), 8);
  assert.deepEqual(await selection(), ['29', '66']);
  await click(row('29') + ' ' + button('隐藏对象'));
  await until(async () => (await drawing('29')).hidden && !(await at(object('29'))), 'remove only the hidden choice from the canvas hit targets');
  await wait(row('29') + '[data-hidden-object="true"]', 'retain the hidden row');
  assert.deepEqual(await selection(), ['29', '66']);
  assert.equal(Boolean((await drawing('66')).hidden), false);
  await click(row('29') + ' ' + button('锁定对象位置'));
  await wait(row('29') + ' ' + button('锁定对象位置') + '[aria-pressed="true"]', 'lock the hidden row without changing either selection');
  assert.deepEqual(await selection(), ['29', '66']);
  assert.equal(Boolean((await drawing('66')).locks?.noMove), false);
  await undo();
  await painted();
  assert.equal(Boolean((await drawing('29')).locks?.noMove), false);
  assert.equal((await drawing('29')).hidden, true);
  await undo();
  await painted();
  assert.equal(Boolean((await drawing('29')).hidden), false);
  await redo();
  await painted();
  await redo();
  await painted();
  assert.equal((await drawing('29')).hidden, true);
  assert.equal((await drawing('29')).locks?.noMove, true);
  assert.deepEqual(readFileSync(file), source);

  await resize(1640, 980);
  await saveDocument();
  verifyChangedSlide(source, readFileSync(file));
  await reopenSavedOffice(groups, canvas);
  await openPane();
  const reopenedOrder = await orders();
  assert.deepEqual(reopenedOrder.pane, rowsInOrder);
  assert.deepEqual(reopenedOrder.canvas, nativeInOrder.filter(id => id !== '29'));
  assert.equal(await at(row('29') + '[data-hidden-object="true"]'), true);
  assert.equal((await drawing('29')).locks.noMove, true);
  assert.equal((await slide()).layout.partPath, originalLayout);
  await present();
  await wait(show + ' [data-presentation-shape="66"]', 'render the surviving drawings in the real show');
  assert.equal(await evaluate(`Boolean(${ui(show + ' [data-presentation-shape="29"]')})`), false);
  await shot('pptx-026-reopened-layer-list-and-show');
  await key('Escape', 27);
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-27-selection-pane-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-026-selection-pane-proof.json'), JSON.stringify({
      rowsInOrder, raised, reopenedOrder, leaf: leaf.id, paneScroll, beforeCanvasScroll,
      after: { hidden: true, locked: true, id: '29', layout: originalLayout },
    }, null, 2) + '\n');
  }
  passed('PPTX-026 front-to-back list, nested disclosure, scoped scroll, and independent object actions');
  await toggleMax(false);
}

export async function checkPptxSelectionRenameDesktop(context) {
  const { call, evaluate, openOffice, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until } = context;
  const { state, drawing, wait, at, painted, key, click, openPane, present } = driver(context);
  const file = join(project, names);
  const source = readFileSync(file);
  const id = '4';
  const field = ui(editor(id));

  await resize(1630, 953);
  await openOffice(names, canvas);
  await openPane();
  const original = await drawing(id);
  const duplicate = await drawing('5');
  assert.notEqual(original.name, duplicate.name);
  const initial = await state();
  await click(choice(id));
  await click(choice(id), 0, 2);
  await wait(editor(id), 'a real double click opens the name editor in the original row');
  assert.equal(await evaluate(`document.activeElement === ${field} && ${field}.value === ${JSON.stringify(original.name)}`), true);
  assert.equal(await evaluate('Boolean(document.querySelector(".form-popover"))'), false);
  await key('a', 65, { shortcut: true, command: 'SelectAll' });
  await call('Input.insertText', { text: 'Temporary object name' });
  await until(() => evaluate(`${field}.value === 'Temporary object name'`), 'type into the row without modifying the PPTX');
  await key('Backspace', 8);
  assert.equal(await evaluate(`${field}.value`), 'Temporary object nam');
  await key('a', 65, { shortcut: true, command: 'SelectAll' });
  assert.equal(await evaluate(`${field}.value.slice(${field}.selectionStart, ${field}.selectionEnd)`), 'Temporary object nam');
  await key('c', 67, { shortcut: true, command: 'Copy' });
  await until(() => evaluate(`navigator.clipboard.readText().then(text => text === 'Temporary object nam')`), 'copy only the selected text in the rename field');
  await key('s', 83, { shortcut: true });
  assert.deepEqual(readFileSync(file), source);
  assert.equal((await state()).revision, initial.revision);
  assert.equal(await evaluate(`${field}.value`), 'Temporary object nam');
  await key('Escape', 27);
  await until(() => evaluate(`!${field} && document.activeElement === ${ui(choice(id))}`), 'Escape restores the original row name and focus');
  assert.equal((await state()).revision, initial.revision);
  assert.deepEqual(await drawing(id), original);

  await click(row(id) + ' ' + button('重命名对象'));
  await wait(editor(id), 'open the same inline field through the dedicated rename button');
  await key('a', 65, { shortcut: true, command: 'SelectAll' });
  await call('Input.insertText', { text: duplicate.name });
  assert.equal((await state()).revision, initial.revision);
  assert.deepEqual(await drawing(id), original);
  await shot('pptx-027-inline-name-before-commit');
  await key('Enter', 13);
  await until(async () => (await drawing(id)).name === duplicate.name, 'the native drawing accepts the duplicate display name');
  await painted();
  assert.equal(await evaluate(`${ui(choice(id))}.getAttribute('aria-label')`), duplicate.name);
  assert.equal(await evaluate(`${ui(choice('5'))}.getAttribute('aria-label')`), duplicate.name);
  const committed = await drawing(id);
  assert.deepEqual(committed.bounds, original.bounds);
  assert.equal(committed.text, original.text);
  assert.deepEqual(await drawing('5'), duplicate);
  assert.equal((await state()).cursor, initial.cursor + 1);
  await until(() => evaluate(`!${field} && document.activeElement === ${ui(choice(id))}`), 'return focus to the renamed row');
  await key('z', 90, { shortcut: true });
  await until(async () => (await drawing(id)).name === original.name, 'undo after leaving the field applies to the committed object name');
  await painted();
  await key('z', 90, { shortcut: true, shift: true });
  await until(async () => (await drawing(id)).name === duplicate.name, 'redo restores the same native object name');
  await painted();
  assert.equal(await at(editor(id)), false);
  assert.deepEqual(readFileSync(file), source);
  await saveDocument();
  verifyChangedSlide(source, readFileSync(file));
  await reopenSavedOffice(names, canvas);
  await openPane();
  assert.deepEqual((await drawing(id)).bounds, original.bounds);
  assert.equal((await drawing(id)).text, original.text);
  assert.deepEqual(await drawing('5'), duplicate);
  assert.equal(await evaluate(`${ui(choice(id))}.getAttribute('aria-label')`), duplicate.name);
  await present();
  const native = show + ` [data-presentation-shape="${id}"]`;
  await wait(native, 'paint the same object during the reopened slideshow');
  assert.equal(await evaluate(`${ui(native)}.textContent.trim()`), original.text);
  await shot('pptx-027-reopened-name-and-authored-text');
  await key('Escape', 27);
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-18-inline-object-name-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-027-inline-object-name-proof.json'), JSON.stringify({
      id, originalName: original.name, repeatedDisplayName: duplicate.name, peerId: duplicate.id,
      authoredText: original.text, bounds: original.bounds, baseRevision: initial.revision,
    }, null, 2) + '\n');
  }
  passed('PPTX-027 inline rename, real focused keys, same names, history, and unchanged native drawing content');
  await toggleMax(false);
}

export async function checkPptxMarqueeDesktop(context) {
  const { call, evaluate, hit, openOffice, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const { state, slide, drawing, wait, painted, key, click, openPane, present } = driver(context);
  const rectangle = selector => evaluate(`${ui(selector)}.getBoundingClientRect().toJSON()`);
  const shapeBox = id => rectangle(object(id));
  const objectIds = state => evaluate(`[...${ui(canvas)}.querySelectorAll('[data-slide-shape]${state}')]
    .map(node => node.dataset.slideShape).sort()`);
  const selected = () => objectIds('.office-active-object');
  const candidate = () => objectIds('[data-slide-marquee-candidate]');
  const undo = () => hit('undo a setup edit', '.office-quick-actions ' + button('撤销') + ':not(:disabled)');
  const redo = () => hit('redo a setup edit', '.office-quick-actions ' + button('重做') + ':not(:disabled)');
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const frame = ({ left, top, right, bottom }, pad = 8) =>
    [{ x: left - pad, y: top - pad }, { x: right + pad, y: bottom + pad }];
  const points = [];

  async function marquee(from, to, expected, { shift = false, cancel = false, shotName } = {}) {
    const before = await state();
    const prior = await selected();
    assert.equal(await evaluate(`(() => {
      const target = document.elementFromPoint(${from.x}, ${from.y});
      return Boolean(target?.closest('.office-slide-workspace') && !target?.closest('[data-slide-shape],button,input'));
    })()`), true, 'a real blank surface must receive the marquee start ' + JSON.stringify(from));
    const modifiers = shift ? 8 : 0;
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...from, modifiers });
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, modifiers, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, modifiers, button: 'left', buttons: 1 });
    await wait(canvas + '[data-slide-marquee-active] .office-slide-marquee', 'paint the actual marquee after crossing the threshold');
    await until(async () => (await candidate()).join() === expected.join(), 'preview eligible objects ' + expected.join(','));
    assert.deepEqual(await selected(), prior);
    assert.equal((await state()).revision, before.revision);
    if (shotName) await shot(shotName);
    if (cancel) await key('Escape', 27);
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, modifiers, button: 'left', clickCount: 1 });
    await until(async () => (await selected()).join() === (cancel ? prior : expected).join(), 'settle the same native selection as the preview');
    assert.deepEqual(await candidate(), []);
    assert.equal((await state()).revision, before.revision);
    assert.equal((await state()).cursor, before.cursor);
    points.push({ from, to, prior, expected, shift, cancel, result: await selected(), revision: before.revision });
  }

  async function fit() {
    await hit('fit the actual paper on screen', '.slide-status-tools ' + button('适应整页'));
    await painted();
    await settle();
  }
  async function open(fixture) {
    await openOffice(fixture, canvas);
    await openPane();
    await fit();
  }

  await resize(1640, 980);
  await open(profiles);
  const rotated = await shapeBox('10');
  const layoutHeight = await evaluate(`${ui(object('10'))}.offsetHeight`);
  assert.ok(rotated.height > layoutHeight + 30, 'rotation extends the visible projected height');
  const [topLeft, bottomRight] = frame(rotated, 7);
  await marquee(topLeft, bottomRight, ['10'], { shotName: 'pptx-021-rotated-group-marquee' });
  await marquee(bottomRight, topLeft, ['10']);
  await marquee(topLeft, { x: rotated.right - 7, y: bottomRight.y }, []);
  await toggleMax(false);

  await open(groups);
  const outer = await shapeBox('43');
  const child = await shapeBox('77');
  const [outerStart, outerEnd] = frame(outer, 7);
  await marquee(outerStart, outerEnd, ['43']);
  await click(choice('77'));
  await marquee({ x: outer.left - 9, y: child.top - 7 }, { x: child.right + 8, y: child.bottom + 8 },
    ['17', '77'], { shotName: 'pptx-021-current-nested-level-marquee' });
  await toggleMax(false);

  await open(names);
  const file = join(project, names);
  const source = readFileSync(file);
  const sourceLayout = (await slide()).layout.partPath;
  const lock = await shapeBox('5');
  const hidden = await shapeBox('6');
  const nativeLock = (await drawing('5')).bounds;
  await click(row('5') + ' ' + button('锁定对象位置'));
  await wait(row('5') + ' ' + button('锁定对象位置') + '[aria-pressed=true]', 'retain the original visible shape with its new position lock');
  await click(row('6') + ' ' + button('隐藏对象'));
  await wait(row('6') + '[data-hidden-object="true"]', 'hide the second object being enclosed by the marquee');
  await painted();
  assert.equal(await evaluate(`Boolean(${ui(object('6'))})`), false);
  const [first, last] = frame({ left: lock.left, top: lock.top, right: hidden.right, bottom: hidden.bottom }, 10);
  await click(choice('4'));
  await marquee(first, last, ['5']);
  assert.equal(await evaluate(`Boolean(${ui(object('5') + ' .office-slide-resize-handles')})`), false);
  assert.deepEqual((await drawing('5')).bounds, nativeLock);
  await click(choice('4'));
  await marquee(first, last, ['4', '5'], { shift: true, cancel: true });
  await marquee(first, last, ['4', '5'], { shift: true, shotName: 'pptx-023-additive-marquee-with-position-lock' });
  await undo();
  await painted();
  assert.equal(Boolean((await drawing('6')).hidden), false);
  await undo();
  await painted();
  assert.equal(Boolean((await drawing('5')).locks?.noMove), false);
  await redo();
  await painted();
  assert.equal((await drawing('5')).locks.noMove, true);
  await redo();
  await painted();
  assert.equal((await drawing('6')).hidden, true);
  assert.deepEqual(readFileSync(file), source);
  await saveDocument();
  verifyChangedSlide(source, readFileSync(file));
  await reopenSavedOffice(names, canvas);
  await openPane();
  assert.equal((await slide()).layout.partPath, sourceLayout);
  assert.deepEqual((await drawing('5')).bounds, nativeLock);
  assert.equal((await drawing('5')).locks.noMove, true);
  await present();
  await wait(show + ' [data-presentation-shape="5"]', 'show the still-visible locked drawing');
  assert.equal(await evaluate(`Boolean(${ui(show + ' [data-presentation-shape="6"]')})`), false);
  await key('Escape', 27);
  await toggleMax(false);

  await open(basename(lockedTable));
  assert.equal((await drawing('6')).locks.noSelect, true);
  await wait(canvas + ' [data-slide-text-object="slide:6"]', 'keep the native unselectable table visible');
  const tableBounds = await rectangle(canvas + ' [data-slide-text-object="slide:6"]');
  const [tableStart, tableEnd] = frame(tableBounds, 9);
  await marquee(tableStart, tableEnd, [], { shotName: 'pptx-023-marquee-skips-unselectable-table' });
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-18-marquee-lock-and-visibility-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-021-and-023-marquee-proof.json'),
      JSON.stringify({ points, rotated, layoutHeight, outer, child, nativeLock, sourceLayout, tableBounds }, null, 2) + '\n');
  }
  passed('PPTX-021 reverse drag, rotated projection, full containment, and nested drawing scope');
  passed('PPTX-023 replace, append, cancel, and respect native visibility and lock permissions');
  await toggleMax(false);
}
