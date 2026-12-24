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
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';

const geometry = 'pptx-18-canvas-geometry-and-groups.pptx';
const guidance = 'pptx-10-saved-view-and-guides.pptx';
export const pptxSmartGuideFixtures = [geometry, guidance];
export const pptxGuideSettingsFixtures = [guidance];
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const stage = '.office-slideshow[open] .office-slideshow-stage';
const button = label => `button[aria-label=${JSON.stringify(label)}]`;
const menu = label => `[role^=menuitem][aria-label=${JSON.stringify(label)}]`;
const shape = id => paper + ` [data-slide-shape="${id}"]`;
const snap = (axis, source = '') => paper + ' .office-slide-smart-guide[data-orientation="'
  + (axis === 'x' ? 'vertical' : 'horizontal') + '"]' + (source ? `[data-slide-snap="${source}"]` : '');
const arrow = axis => paper + ` .office-slide-spacing-guide[data-axis="${axis}"]`;
const grid = paper + ' .office-slide-grid';
const manual = index => paper + ` .office-slide-guide-drag[data-slide-guide-index="${index}"]`;
const readout = '.office-slide-gesture-readout';
const pt = 12_700;

export function pptxGuideDesktopDriver(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, ui, until } = context;
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const status = () => activeDocument().then(id => host.runtime.dispatch('document.status', { id }));
  const drawing = async id => (await deck()).slides[0].elements.find(item => item.id === id);
  const existing = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const wait = (selector, label) => until(() => existing(selector), label);
  const box = selector => evaluate(`${ui(selector)}.getBoundingClientRect().toJSON()`);
  const nextFrame = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const tab = label => hit('open ' + label + ' ribbon', ribbon + ` [role=tab][aria-label=${JSON.stringify(label)}]`);
  const tool = label => hit(label, ribbon + ' ' + button(label));
  const history = label => hit(label + ' one native mutation', '.office-quick-actions ' + button(label) + ':not(:disabled)');
  const painted = async (target = paper) => {
    const revision = String((await status()).revision);
    await until(() => evaluate(`${ui(target)}?.dataset.documentRevision === ${JSON.stringify(revision)}`), 'paint the committed revision');
    await nextFrame();
  };
  const edit = async () => {
    if (await existing(button('编辑') + '.document-mode')) await hit('enter editable view', button('编辑') + '.document-mode');
    await wait(button('只读') + '.document-mode:not([aria-busy])', 'finish entering the native editor');
    await painted('.office-center .document-body .slide-surface[data-document-page][data-slide-animation-current]:not([hidden])');
  };
  const open = async name => {
    await openOffice(name, paper);
    await edit();
    await hit('fit the whole native paper', '.slide-status-tools ' + button('适应整页'));
    await nextFrame();
  };
  const key = async (key, code, type, modifiers = 0) => call('Input.dispatchKeyEvent', {
    type, key, code: key === 'Alt' ? 'AltLeft' : key, windowsVirtualKeyCode: code, modifiers,
  });
  const cancel = async () => {
    await key('Escape', 27, 'rawKeyDown');
    await key('Escape', 27, 'keyUp');
  };
  const mouse = (type, point, modifiers = 0) => call('Input.dispatchMouseEvent', {
    type, ...point, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1, modifiers,
  });
  const hitShape = id => until(() => evaluate(`(() => {
    const drawing = ${ui(shape(id))};
    const box = drawing?.getBoundingClientRect();
    if (!box?.width) return;
    for (const h of [.18, .34, .71, .46, .82]) for (const v of [.22, .74, .37, .61, .5]) {
      const x = box.left + h * box.width, y = box.top + v * box.height;
      const target = document.elementFromPoint(x, y);
      if (target?.closest('[data-slide-shape]') === drawing && !target.closest('button,input,a,textarea,[data-slide-text-offset]')) return { x, y };
    }
  })()`), 'find a tangible part of native drawing ' + id);
  const previewBounds = async id => {
    const [{ slideSize }, canvas, bounds] = await Promise.all([deck(), box(paper), box(shape(id))]);
    return { x: (bounds.left - canvas.left) / canvas.width * slideSize.width,
      y: (bounds.top - canvas.top) / canvas.height * slideSize.height };
  };
  function guideRibbon(label) {
    return until(() => evaluate(`(() => {
      const inline = ${ui(ribbon + ' ' + button(label))};
      if (inline?.getClientRects().length) return ${JSON.stringify(ribbon + ' ' + button(label))};
      const popup = ${ui('.office-group-popup ' + button(label))};
      if (popup?.getClientRects().length) return ${JSON.stringify('.office-group-popup ' + button(label))};
      const group = ${ui(ribbon + ' ' + button('参考线') + '.office-group-trigger')};
      if (group?.getClientRects().length) group.click();
    })()`), 'reach the current ' + label + ' ribbon control');
  }
  async function settings(label) {
    await tab('视图');
    const control = await guideRibbon('网格与吸附');
    await hit('open the native view snapping controls', control);
    await wait(menu(label), 'reach the ' + label + ' menu item');
    await hit(label, menu(label));
  }
  async function drag(id, use) {
    await painted();
    const anchor = await hitShape(id);
    const initial = (await drawing(id)).bounds;
    const before = await status();
    const dimensions = (await deck()).slideSize;
    const canvas = await box(paper);
    const scale = { x: dimensions.width / canvas.width, y: dimensions.height / canvas.height };
    let point = anchor;
    let suspended = false;
    await mouse('mousePressed', anchor);
    try {
      await use({
        initial, scale,
        async to(x = initial.x, y = initial.y, dx = 0, dy = 0) {
          point = { x: anchor.x + (x - initial.x) / scale.x + dx, y: anchor.y + (y - initial.y) / scale.y + dy };
          await mouse('mouseMoved', point, suspended ? 1 : 0);
          await wait(readout, 'paint the current drag');
          await nextFrame();
          assert.equal((await status()).revision, before.revision);
        },
        async holdAlt(held) {
          await key('Alt', 18, held ? 'rawKeyDown' : 'keyUp', held ? 1 : 0);
          suspended = held;
          await nextFrame();
        },
      });
    } finally {
      await mouse('mouseReleased', point, suspended ? 1 : 0);
      if (suspended) await key('Alt', 18, 'keyUp');
    }
    await until(() => evaluate(`!${ui(readout)} && !${ui(paper + ' .office-slide-smart-guide,.office-slide-spacing-guide')}`),
      'remove all drag aids at release');
    return before;
  }
  const present = async () => {
    await tab('放映');
    await tool('从当前页放映');
    await wait(stage, 'show the actual slide stage');
    assert.equal(await evaluate(`Boolean(${ui(stage + ' :is(.office-slide-grid,.office-slide-guide,.office-slide-spacing-guide)')})`), false);
  };
  return { deck, status, drawing, wait, box, edit, open, tab, tool, history, painted, mouse, cancel, nextFrame, hitShape,
    previewBounds, guideRibbon, settings, drag, present };
}

function changedParts(source, updated, expected) {
  const a = unzipSync(source), b = unzipSync(updated);
  assert.deepEqual(Object.keys(a).sort(), Object.keys(b).sort());
  assert.deepEqual(Object.keys(a).filter(path => !Buffer.from(a[path]).equals(b[path])).sort(), expected.toSorted());
}

export async function checkPptxSmartGuidesDesktop(context) {
  const { evaluate, hit, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, passed } = context;
  const { deck, status, drawing, wait, box, edit, open, history, painted, cancel, previewBounds, settings, drag, present } = pptxGuideDesktopDriver(context);
  const proof = {};
  const noSnap = axis => until(() => evaluate(`!${ui(snap(axis))} && !${ui(arrow(axis))}`), 'suspend the current guide without moving the pointer');
  const snapStyle = (axis, source) => evaluate(`getComputedStyle(${ui(snap(axis, source))}).border${axis === 'x' ? 'Left' : 'Top'}Color`);
  const markerDistance = axis => evaluate(`[...document.querySelectorAll(${JSON.stringify(arrow(axis))})].map(node => ({
    native: Number(node.dataset.slideSnapDistance), caption: node.textContent,
    color: getComputedStyle(node).color, head: getComputedStyle(node, '::before').transform,
  }))`);
  const closeShow = () => hit('leave the actual slideshow', '.office-slideshow[open] ' + button('关闭'));
  const shapeAt = (id, axis, expected) => until(async () => {
    const item = await drawing(id);
    return Math.abs(item.bounds[axis] - expected) <= 1 && item.bounds;
  }, 'publish the previewed object coordinate ' + expected);
  const withoutMove = async (id, test) => {
    const unchanged = await status();
    await drag(id, async action => {
      await test(action);
      await cancel();
    });
    assert.equal((await status()).revision, unchanged.revision);
  };
  async function pulseAlt(action, axis, source, id, free, fixed, scale) {
    await action.holdAlt(true);
    await noSnap(axis);
    assert.ok(Math.abs((await previewBounds(id))[axis] - free) <= scale * .65);
    await action.holdAlt(false);
    await wait(snap(axis, source), 'resume the setting while the pointer stays put');
    assert.ok(Math.abs((await previewBounds(id))[axis] - fixed) <= scale * .35);
  }

  await resize(1680, 1000);
  await open(geometry);
  await switchDesktopTheme(context, '深色', 'dark');
  const original = readFileSync(join(project, geometry));
  const current = await deck();
  const layout = current.slides[0].layout.partPath;
  const model = await drawing('4');
  const target = (current.slideSize.width - model.bounds.width) / 2;
  await withoutMove('4', async action => {
    await action.to(target, action.initial.y, 3.5);
    await wait(snap('x', 'page-center'), 'align the moving drawing center to the native page center');
    const [page, line] = await Promise.all([box(paper), box(snap('x', 'page-center'))]);
    assert.ok(Math.abs(line.left - page.left - page.width / 2) <= .6);
    assert.ok(line.height >= page.height - .6);
    proof.dark = await snapStyle('x', 'page-center');
    await shot('pptx-048-smart-center-dark');
  });
  await switchDesktopTheme(context, '浅色', 'light');
  await withoutMove('4', async action => {
    await action.to(0, action.initial.y, 3.5);
    await wait(snap('x', 'page-edge'), 'align the moving drawing to the native page edge');
    const [page, line] = await Promise.all([box(paper), box(snap('x', 'page-edge'))]);
    assert.ok(Math.abs(line.left - page.left) <= .6);
    proof.light = await snapStyle('x', 'page-edge');
    assert.notEqual(proof.dark, proof.light);
    await shot('pptx-048-smart-page-edge-light');
  });
  const a = (await drawing('4')).bounds, b = (await drawing('5')).bounds, c = (await drawing('6')).bounds;
  const horizontalGap = b.x - a.x - a.width;
  const horizontalTarget = b.x + b.width + horizontalGap;
  await withoutMove('6', async action => {
    await action.to(horizontalTarget, b.y + pt, -3);
    await wait(arrow('x'), 'show both equal gaps before Escape cancels the preview');
  });
  assert.deepEqual((await drawing('6')).bounds, c);
  const horizontalBefore = await drag('6', async action => {
    await action.to(horizontalTarget, b.y + pt, -3);
    await wait(arrow('x'), 'draw the equal horizontal spaces between the three aligned shapes');
    proof.horizontalGaps = await markerDistance('x');
    assert.deepEqual(proof.horizontalGaps.map(mark => mark.native), [horizontalGap, horizontalGap]);
    assert.ok(proof.horizontalGaps.every(mark => mark.caption.endsWith(' pt') && mark.head !== 'none'));
    await shot('pptx-050-horizontal-equal-gaps');
  });
  const horizontal = await shapeAt('6', 'x', horizontalTarget);
  assert.equal((await status()).cursor, horizontalBefore.cursor + 1);
  await history('撤销');
  await shapeAt('6', 'x', c.x);
  await history('重做');
  await shapeAt('6', 'x', horizontalTarget);
  await drag('4', async action => {
    await action.to(b.x, action.initial.y, -3.5);
    await wait(snap('x', 'object'), 'show the smart guide between the two object projections');
    const [first, second, line] = await Promise.all([box(shape('4')), box(shape('5')), box(snap('x', 'object'))]);
    assert.ok(Math.abs(line.top - Math.min(first.top, second.top)) <= .6, JSON.stringify({ first, second, line }));
    assert.ok(Math.abs(line.bottom - Math.max(first.bottom, second.bottom)) <= .6);
    await pulseAlt(action, 'x', 'object', '4', b.x - 3.5 * action.scale.x, b.x, action.scale.x);
  });
  await shapeAt('4', 'x', b.x);
  await history('撤销');
  await shapeAt('4', 'x', a.x);
  await history('重做');
  await shapeAt('4', 'x', b.x);
  await saveDocument();
  changedParts(original, readFileSync(join(project, geometry)), ['ppt/slides/slide1.xml']);
  await reopenSavedOffice(geometry, paper);
  await edit();
  assert.equal((await deck()).slides[0].layout.partPath, layout);
  assert.deepEqual((await drawing('6')).bounds, horizontal);
  await shapeAt('4', 'x', b.x);
  await present();
  const stagePosition = await evaluate(`(() => {
    const stage = ${ui(stage)}, paper = stage.querySelector('.slide-surface').getBoundingClientRect();
    const drawing = stage.querySelector('[data-presentation-shape="4"]').getBoundingClientRect();
    return (drawing.left - paper.left) / paper.width;
  })()`);
  assert.ok(Math.abs(stagePosition - b.x / current.slideSize.width) < .001);
  await closeShow();
  await toggleMax(false);

  await open(guidance);
  const verticalOriginal = readFileSync(join(project, guidance));
  const initialLayout = (await deck()).slides[0].layout.partPath;
  await settings('智能对齐线');
  await painted();
  const high = (await drawing('3')).bounds, low = (await drawing('4')).bounds, marker = (await drawing('5')).bounds;
  const verticalTarget = (high.y + high.height + low.y - marker.height) / 2;
  await drag('5', async action => {
    await action.to(action.initial.x, verticalTarget, 0, 3.5);
    await wait(arrow('y'), 'draw the balanced vertical spaces on both sides of the moving marker');
    proof.verticalGaps = await markerDistance('y');
    assert.equal(proof.verticalGaps.length, 2);
    assert.ok(Math.abs(proof.verticalGaps[0].native - proof.verticalGaps[1].native) <= 1);
    await shot('pptx-050-vertical-equal-gaps');
  });
  const vertical = await shapeAt('5', 'y', verticalTarget);
  await history('撤销');
  await shapeAt('5', 'y', marker.y);
  await history('重做');
  await shapeAt('5', 'y', verticalTarget);
  await saveDocument();
  changedParts(verticalOriginal, readFileSync(join(project, guidance)), ['ppt/slides/slide1.xml', 'ppt/viewProps.xml']);
  await reopenSavedOffice(guidance, paper);
  await edit();
  const cold = await deck();
  assert.equal(cold.viewProperties.snapToObjects, true);
  assert.equal(cold.slides[0].layout.partPath, initialLayout);
  assert.deepEqual((await drawing('5')).bounds, vertical);
  await present();
  const stageY = await evaluate(`(() => {
    const stage = ${ui(stage)}, paper = stage.querySelector('.slide-surface').getBoundingClientRect();
    const drawing = stage.querySelector('[data-presentation-shape="5"]').getBoundingClientRect();
    return (drawing.top - paper.top) / paper.height;
  })()`);
  assert.ok(Math.abs(stageY - verticalTarget / cold.slideSize.height) < .001);
  await shot('pptx-050-reopened-spacing-playback');
  await closeShow();
  if (savedChecklistSamples) {
    copyFileSync(join(project, geometry), join(savedChecklistSamples, 'pptx-18-horizontal-smart-spacing-reopened.pptx'));
    copyFileSync(join(project, guidance), join(savedChecklistSamples, 'pptx-10-vertical-smart-spacing-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-smart-guides-proof.json'),
      JSON.stringify({ ...proof, horizontal, vertical, layout, initialLayout, stagePosition, stageY }, null, 2) + '\n');
  }
  passed('PPTX-048 peer and page alignment, both themes, exact committed coordinates');
  passed('PPTX-050 equal gaps in both axes, native history and reopened playback');
  passed('PPTX-051 Option temporarily suspends intelligent snapping');
  await toggleMax(false);
}

export async function checkPptxGuideSettingsDesktop(context) {
  const { call, evaluate, hit, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, ui, until, passed } = context;
  const { deck, status, drawing, wait, box, edit, open, tab, tool, history, painted, mouse, cancel, nextFrame,
    previewBounds, guideRibbon, settings, drag, present } = pptxGuideDesktopDriver(context);
  const settingsNow = async () => (await deck()).viewProperties;
  const stateOf = async (get, expected, description) => until(async () => {
    const actual = await get();
    return JSON.stringify(actual) === JSON.stringify(expected) ? { actual } : undefined;
  }, description);
  const viewField = (field, expected) => stateOf(async () => (await settingsNow())[field], expected, 'publish saved view field ' + field);
  const modelPosition = (expected, id = '5') => stateOf(async () => (await drawing(id)).bounds.x, expected, 'publish the exact native X coordinate');
  const ribbonGuide = async label => {
    await tab('视图');
    await hit(label, await guideRibbon(label));
  };
  const form = '.form-popover form';
  const completeForm = async (values, label) => {
    await until(() => evaluate(`Boolean(${ui(form)})`), 'open ' + label);
    for (const [name, value] of Object.entries(values)) {
      const field = form + ` [aria-label=${JSON.stringify(name)}]`;
      await evaluate(`${ui(field)}.value = ${JSON.stringify(value)}`);
    }
    await evaluate(`${ui(form)}.requestSubmit()`);
    await until(() => evaluate(`!${ui(form)}`), 'close ' + label + ' after native commit');
    await painted();
  };
  const gridSpacing = async (width, height) => {
    await settings('网格间距');
    await completeForm({ '水平间距（pt）': String(width), '垂直间距（pt）': String(height) }, 'the native grid spacing form');
    await viewField('gridSpacing', { width: width * pt, height: height * pt });
  };
  const gridShown = () => evaluate(`getComputedStyle(${ui(grid)}).display !== 'none'`);
  const guidePosition = (i, expected) => stateOf(async () => (await settingsNow()).guides[i]?.position, expected, 'publish native guide coordinates');
  const activeSource = () => evaluate(`${ui(snap('x'))}?.dataset.slideSnap ?? null`);
  const proof = {};
  const clean = () => until(() => evaluate(`!${ui(readout)} && !${ui(snap('x'))} && !${ui(snap('y'))}`), 'remove the previous drag readout and smart guide');
  const zoom = async percent => {
    const field = ui('.slide-zoom-controls input[data-zoom]');
    await evaluate(`${field}.focus(); ${field}.select()`);
    await call('Input.insertText', { text: String(percent) + '%' });
    await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
    await until(() => evaluate(`${field}.value === "${percent}%"`), 'set actual slide zoom');
    await nextFrame();
  };

  await resize(1680, 1000);
  await open(guidance);
  const sourcePath = join(project, guidance);
  const original = readFileSync(sourcePath);
  const native = await deck();
  const layout = native.slides[0].layout.partPath;
  const before = (await drawing('5')).bounds;
  const reference = native.viewProperties.guides[0].position;
  assert.equal(reference, 144 * pt);
  assert.equal(native.viewProperties.snapToGrid, false);
  assert.equal(await gridShown(), false);
  await gridSpacing(73.5, 36);
  await settings('吸附到网格');
  await viewField('snapToGrid', true);
  await painted();
  proof.priority = [];
  const historyAtDrag = await drag('5', async action => {
    const competingGrid = 147 * pt;
    assert.ok((competingGrid - reference) / action.scale.x < 5);
    const probe = async (delta, expected) => {
      await action.to(reference, action.initial.y, delta);
      const source = await activeSource();
      if (expected) assert.equal(source, expected);
      else assert.notEqual(source, 'reference');
      proof.priority.push({ delta, source, screenX: (await previewBounds('5')).x / action.scale.x });
    };
    await probe(4.4, 'reference');
    await wait(snap('x', 'reference'), 'prioritize the guide over the nearer grid point');
    await probe(6.8, 'reference');
    await probe(9.4);
    await probe(6.2);
    await probe(-3.8, 'reference');
    await action.holdAlt(true);
    assert.equal(await activeSource(), null);
    assert.ok(Math.abs((await previewBounds('5')).x - (reference - 3.8 * action.scale.x)) <= action.scale.x * .65);
    await action.holdAlt(false);
    await wait(snap('x', 'reference'), 'restore the reference snap with the same pointer location');
    await shot('pptx-049-reference-priority-and-hysteresis');
  });
  await modelPosition(reference);
  assert.equal((await status()).cursor, historyAtDrag.cursor + 1);
  await history('撤销');
  await modelPosition(before.x);
  await history('重做');
  await modelPosition(reference);
  await painted();

  async function moveGuide(index, axis, target, abort = false) {
    await wait(manual(index), 'mount the native guide to drag');
    const paperBox = await box(paper);
    const line = await box(manual(index));
    const object = await box(shape('5'));
    const start = axis === 'x' ? { x: line.left + .4, y: object.top + object.height * .33 }
      : { x: paperBox.left + paperBox.width * .33, y: line.top + .4 };
    const old = (await settingsNow()).guides[index].position;
    const length = axis === 'x' ? paperBox.width : paperBox.height;
    const nativeLength = axis === 'x' ? native.slideSize.width : native.slideSize.height;
    const end = { ...start, [axis]: start[axis] + (target - old) * length / nativeLength };
    const hit = await evaluate(`document.elementFromPoint(${start.x}, ${start.y})?.closest('.office-slide-guide-drag')?.dataset.slideGuideIndex`);
    assert.equal(hit, String(index), 'the dedicated guide owns the actual pointer at the crossing');
    const cleanRevision = (await status()).revision;
    await mouse('mousePressed', start);
    await mouse('mouseMoved', end);
    const expectedText = axis.toUpperCase() + ' ' + target / pt + ' pt';
    await until(() => evaluate(`${ui(readout)}?.textContent === ${JSON.stringify(expectedText)}`), 'show the native guide coordinate while dragging');
    assert.equal((await status()).revision, cleanRevision);
    assert.equal((await settingsNow()).guides[index].position, old);
    assert.equal((await drawing('5')).bounds.x, reference);
    if (abort) await cancel();
    else await shot('pptx-053-drag-' + axis + '-guide-position-readout');
    await mouse('mouseReleased', end);
    await guidePosition(index, abort ? old : target);
    if (!abort) await painted();
    await clean();
    if (abort) assert.equal((await status()).revision, cleanRevision);
    assert.equal((await drawing('5')).bounds.x, reference);
  }
  await moveGuide(0, 'x', 174 * pt, true);
  await moveGuide(0, 'x', 180 * pt);
  await history('撤销');
  await guidePosition(0, reference);
  await history('重做');
  await guidePosition(0, 180 * pt);
  await ribbonGuide('添加参考线');
  await completeForm({ '方向': 'horizontal', '位置（pt）': '300' }, 'the create guide form');
  await guidePosition(2, 300 * pt);
  await moveGuide(2, 'y', 318 * pt);
  await ribbonGuide('删除参考线');
  await hit('remove the newly dragged horizontal guide', menu('水平 · 318 pt'));
  await stateOf(async () => (await settingsNow()).guides.length, 2, 'remove just the chosen guide');
  await history('撤销');
  await guidePosition(2, 318 * pt);
  await history('重做');
  await stateOf(async () => (await settingsNow()).guides.length, 2, 'redo deleting the same guide');
  await painted();
  await ribbonGuide('显示参考线');
  await viewField('showGuides', false);
  await painted();
  assert.equal(await gridShown(), false);

  const gridTarget = 220.5 * pt;
  const gridTargetY = 216 * pt;
  const gridLocation = (x, y) => stateOf(async () => {
    const bounds = (await drawing('5')).bounds;
    return [bounds.x, bounds.y];
  }, [x, y], 'publish the exact native grid coordinates in both axes');
  await drag('5', async action => {
    await action.to(gridTarget, gridTargetY, 3.4, -3.1);
    await wait(snap('x', 'grid'), 'snap to the native grid while the dot grid is hidden');
    await wait(snap('y', 'grid'), 'snap to the separately spaced vertical grid axis');
    assert.equal(await gridShown(), false);
    await action.holdAlt(true);
    assert.equal(await activeSource(), null);
    assert.equal(await evaluate(`Boolean(${ui(snap('y'))})`), false);
    const free = await previewBounds('5');
    assert.ok(Math.abs(free.x - (gridTarget + 3.4 * action.scale.x)) <= action.scale.x * .65);
    assert.ok(Math.abs(free.y - (gridTargetY - 3.1 * action.scale.y)) <= action.scale.y * .65);
    await action.holdAlt(false);
    await wait(snap('x', 'grid'), 'restore snap to grid at the same pointer position');
    await wait(snap('y', 'grid'), 'restore vertical snap to grid at the same pointer position');
    await shot('pptx-055-hidden-grid-snap');
  });
  await gridLocation(gridTarget, gridTargetY);
  await history('撤销');
  await gridLocation(reference, before.y);
  await history('重做');
  await gridLocation(gridTarget, gridTargetY);
  await painted();
  await tab('视图');
  await tool('网格');
  await until(gridShown, 'show the grid independently of the snap setting');
  await settings('吸附到网格');
  await viewField('snapToGrid', false);
  await painted();
  const printedX = 294 * pt;
  await drag('5', async action => {
    await action.to(printedX, action.initial.y, 3.4);
    assert.equal(await gridShown(), true);
    assert.equal(await activeSource(), null);
    assert.ok(Math.abs((await previewBounds('5')).x - (printedX + 3.4 * action.scale.x)) <= action.scale.x * .65);
    await cancel();
  });
  await gridLocation(gridTarget, gridTargetY);
  await gridSpacing(3, 4);
  const measureGrid = async () => {
    const [canvas, pitches] = await Promise.all([box(paper), evaluate(`${ui(grid)}.style.backgroundSize.split(' ').map(parseFloat)`)]);
    return pitches.map((pitch, i) => ({
      dip: pitch * (i ? canvas.height : canvas.width) / 100,
      multiple: pitch / 100 * (i ? native.slideSize.height / (4 * pt) : native.slideSize.width / (3 * pt)),
    }));
  };
  await zoom(10);
  proof.lowZoomGrid = await measureGrid();
  assert.ok(proof.lowZoomGrid.every(value => value.dip >= 6.95 && value.multiple > 1 && Math.abs(value.multiple % 1) < .01));
  await zoom(200);
  proof.highZoomGrid = await measureGrid();
  assert.ok(proof.highZoomGrid.every(value => value.dip >= 6.95 && Math.abs(value.multiple - 1) < .01));
  await settings('吸附到网格');
  await viewField('snapToGrid', true);
  await painted();
  await ribbonGuide('显示参考线');
  await viewField('showGuides', true);
  await hit('fit the complete saved slide', '.slide-status-tools ' + button('适应整页'));
  await painted();
  const finalView = await settingsNow();
  assert.equal((await deck()).slides[0].layout.partPath, layout);
  assert.deepEqual(readFileSync(sourcePath), original);
  await saveDocument();
  changedParts(original, readFileSync(sourcePath), ['ppt/slides/slide1.xml', 'ppt/viewProps.xml']);
  await reopenSavedOffice(guidance, paper);
  await edit();
  assert.deepEqual(await settingsNow(), finalView);
  await gridLocation(gridTarget, gridTargetY);
  assert.equal((await deck()).slides[0].layout.partPath, layout);
  await wait(manual(0), 'restore the repositioned guide on the reopened paper');
  if (!await gridShown()) {
    await tab('视图');
    await tool('网格');
  }
  await until(gridShown, 'show the reopened native grid in the editing view');
  await shot('pptx-055-reopened-native-grid-and-guides');
  await present();
  const projected = await evaluate(`(() => {
    const stage = ${ui(stage)}, paper = stage.querySelector('.slide-surface').getBoundingClientRect();
    const drawing = stage.querySelector('[data-presentation-shape="5"]').getBoundingClientRect();
    return [(drawing.left - paper.left) / paper.width, (drawing.top - paper.top) / paper.height];
  })()`);
  assert.ok(Math.abs(projected[0] - gridTarget / native.slideSize.width) < .001);
  assert.ok(Math.abs(projected[1] - gridTargetY / native.slideSize.height) < .001);
  await shot('pptx-055-playback-without-editing-grid');
  await hit('leave the actual slideshow', '.office-slideshow[open] ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(sourcePath, join(savedChecklistSamples, 'pptx-10-grid-and-manual-guides-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-guide-settings-proof.json'),
      JSON.stringify({ ...proof, before, reference, finalView, gridTarget, gridTargetY, projected, layout }, null, 2) + '\n');
  }
  passed('PPTX-049 fixed guide priority, acquire at 5 DIP, retain until 8 DIP, and reverse');
  passed('PPTX-051 Option suspends grid and manual guide snapping at a stationary pointer');
  passed('PPTX-053 create, capture, drag, cancel and delete native guides without moving overlapping objects');
  passed('PPTX-055 grid pitch, density, independent snapping and visibility, and reopened playback');
  await toggleMax(false);
}
export async function checkPptxGuideFollowDesktop(context) {
  const { evaluate, hit, valueOf, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, ui, until, passed } = context;
  const { deck, status, box, open, wait, settings, painted, mouse, cancel, history } = pptxGuideDesktopDriver(context);
  await resize(1680, 1000);
  await open(guidance);
  const initial = await deck();
  const state = async () => {
    const d = await deck();
    return { guide: d.viewProperties.guides[0].position, spacing: d.viewProperties.gridSpacing,
      objects: d.slides[0].elements.map(e => [e.id, e.bounds]) };
  };
  const before = await state();
  const form = '.form-popover[aria-label="网格和参考线"]';
  const field = name => form + ' [aria-label="' + name + '"]';
  const openDialog = async () => {
    await settings('网格和参考线');
    await wait(field('水平间距（厘米）'), 'centimetre spacing');
  };
  const submit = async () => {
    await hit('save grid settings', form + ' button[type=submit]');
    await until(() => evaluate('!' + ui(form)), 'close grid settings');
    await painted();
  };
  const visible = () => evaluate('getComputedStyle(' + ui(grid) + ').display !== "none"');
  const start = (await status()).revision;
  await openDialog();
  await valueOf(field('对象随参考线移动'), 'true');
  await valueOf(field('屏幕上显示网格'), 'true');
  const pitch = field('水平间距（厘米）');
  const arrow = async (key, code) => {
    await evaluate(ui(pitch) + '.focus()');
    for (const type of ['rawKeyDown', 'keyUp']) await context.call('Input.dispatchKeyEvent',
      { type, key, code: key, windowsVirtualKeyCode: code });
    return evaluate(ui(pitch) + '.valueAsNumber');
  };
  await valueOf(pitch, '0.01');
  assert.equal(await arrow('ArrowDown',40),.01);
  assert.equal(await arrow('ArrowUp',38),.02);
  await valueOf(pitch,'0');
  await hit('test an invalid spacing', form + ' button[type=submit]');
  assert.ok(await evaluate(ui(pitch) + '.validity.rangeUnderflow'));
  assert.equal((await status()).revision, start);
  await cancel();
  assert.equal(await visible(), false);
  assert.equal((await status()).revision, start);
  await openDialog();
  assert.equal(await evaluate(ui(field('对象随参考线移动')) + '.value'), 'false');
  await valueOf(field('水平间距（厘米）'), '0.2');
  await valueOf(field('垂直间距（厘米）'), '0.2');
  await valueOf(field('屏幕上显示网格'), 'true');
  await submit();
  const configured = { ...before, spacing: { width: 72000, height: 72000 } };
  assert.deepEqual(await state(), configured);
  assert.equal(await visible(), true);

  const move = async (to, follow, abort = false) => {
    const original = await state();
    const old = await status();
    const sheet = await box(paper);
    const line = await box(manual(0));
    const start = { x: line.left + .4, y: sheet.top + sheet.height * .52 };
    const end = { ...start, x: start.x + (to - original.guide) * sheet.width / initial.slideSize.width };
    await mouse('mousePressed', start);
    await mouse('mouseMoved', end);
    await until(() => evaluate(ui(readout) + '?.textContent === "X ' + to / pt + ' pt"'), 'live guide coordinates');
    assert.equal(await evaluate('Boolean(' + ui(shape('5')) + '.style.translate)'), follow);
    assert.equal(await evaluate('Boolean(' + ui(shape('4')) + '.style.translate)'), false);
    assert.deepEqual(await state(), original);
    if (abort) await cancel();
    await mouse('mouseReleased', end);
    if (abort) {
      await until(() => evaluate('!' + ui(readout)), 'clear transient guide');
      assert.equal((await status()).revision, old.revision);
      assert.deepEqual(await state(), original);
      return;
    }
    await until(async () => (await state()).guide === to, 'persist guide');
    await painted();
    const expected = structuredClone(original);
    expected.guide = to;
    if (follow) expected.objects.find(e => e[0] === '5')[1].x += to - original.guide;
    assert.deepEqual(await state(), expected);
    assert.equal((await status()).cursor, old.cursor + 1);
  };
  await move(252 * pt, false);
  const aligned = await state();
  assert.equal(aligned.objects.find(e => e[0] === '5')[1].x, aligned.guide);
  const cleanRevision = (await status()).revision;
  await openDialog();
  await valueOf(field('屏幕上显示网格'), 'false');
  await valueOf(field('对象随参考线移动'), 'true');
  await submit();
  assert.equal(await visible(), false);
  assert.equal((await status()).revision, cleanRevision);
  await move(306 * pt, true, true);
  await move(288 * pt, true);
  const after = await state();
  for (const [action, expected] of [['撤销', aligned], ['重做', after]]) {
    await history(action);
    await until(async () => (await state()).guide === expected.guide, 'undo and redo guide and drawing together');
    assert.deepEqual(await state(), expected);
    await painted();
  }
  await saveDocument();
  await reopenSavedOffice(guidance, paper);
  assert.deepEqual(await state(), after);
  if (savedChecklistSamples) {
    copyFileSync(join(project, guidance), join(savedChecklistSamples, 'U-J18.pptx'));
    writeFileSync(join(savedChecklistSamples, 'guide-follow.json'), JSON.stringify({ before, configured, aligned, after }));
  }
  passed('U-J08 U-J14 U-J15 U-J18');
}
export async function checkPptxViewZoomDesktop(context) {
  const { evaluate, hit, resize, savedChecklistSamples, ui, until, valueOf, passed } = context;
  const { open, nextFrame, tab, tool, wait, box, status, cancel } = pptxGuideDesktopDriver(context);
  await resize(1670, 1050);
  await open(guidance);
  const initial = await status();
  await tab('视图');
  await tool('标尺');
  await wait('.office-slide-ruler-x:not([hidden])', 'horizontal ruler');
  const dialog = '.form-popover[aria-label="显示比例"]';
  const custom = dialog + ' input[aria-label="百分比"]';
  const submit = () => hit('apply zoom percentage', dialog + ' button[type=submit]');
  const state = () => evaluate(ui('.slide-status-tools input[data-zoom]') + '.value');
  const show = async () => {
    await tool('显示比例选项');
    await wait(custom, 'show all zoom options');
  };
  await show();
  assert.deepEqual(await evaluate('[...'+ui(dialog+' select')+'.options].map(o=>o.textContent)'),
    ['最佳','400%','200%','100%','66%','50%','33%','自定义']);
  const original = await state();
  for (const value of ['9','401','']) {
    await evaluate(ui(custom) + '.focus();' + ui(custom) + '.select()');
    if (value) await context.call('Input.insertText', { text: value });
    else for (const type of ['keyDown','keyUp']) await context.call('Input.dispatchKeyEvent',
      { type, key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8 });
    assert.equal(await evaluate(ui(dialog + ' select') + '.value'), 'custom');
    await submit();
    await wait(dialog + ' [role=alert]:not([hidden])', 'out of range');
    assert.equal(await state(), original);
  }
  await cancel();
  const proof = [];
  for (const percent of [400, 200, 100, 66, 50, 33, 73]) {
    await show();
    if (percent === 73) {
      await valueOf(dialog+' select', 'custom');
      await valueOf(custom, '73');
    } else await valueOf(dialog+' select', String(percent));
    await submit();
    await until(async () => (await state()) === percent + '%', 'set ' + percent);
    await nextFrame();
    const area = await box(paper);
    const axes = [];
    for (const axis of ['x', 'y']) {
      const track = '.office-slide-ruler-' + axis;
      const ticks = await evaluate(`[...${ui(track)}.querySelectorAll('[data-ruler-centimeters]')].map(t=>{
        const side = '${axis}' === 'x' ? 'left' : 'top';
        return { cm: Number(t.dataset.rulerCentimeters), text: t.textContent,
          at: t.parentElement.getBoundingClientRect()[side] + parseFloat(t.style[side]) };
      })`);
      const horizontal = axis === 'x';
      const length = horizontal ? area.width : area.height;
      const center = (horizontal ? area.left : area.top) + length / 2;
      const emu = horizontal ? 12192000 : 6858000;
      const info = { axis, percent, length, center, ticks };
      assert.ok(ticks.length >= 2);
      for (const tick of ticks) {
        assert.equal(tick.text, String(Math.abs(tick.cm)));
        assert.ok(Math.abs(tick.at - center - length * 360000 * tick.cm / emu) < .2, JSON.stringify(info));
      }
      if (percent <= 66) assert.ok(ticks[0].cm < 0 && ticks.at(-1).cm > 0 && ticks.some(t=>t.cm===0));
      axes.push(info);
    }
    proof.push(axes);
  }
  await show();
  await valueOf(dialog+' select', 'fit');
  await submit();
  await until(() => evaluate(ui(ribbon + ' ' + button('适应窗口')) + '.ariaPressed==="true"'), 'automatic size');
  const fit = await state();
  await resize(998, 940);
  await until(async () => await state() !== fit, 'update automatic zoom');
  assert.equal((await status()).revision, initial.revision);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'view-zoom.json'), JSON.stringify({ proof, fit, narrow: await state() }));
  passed('U-J05 U-J10');
}
