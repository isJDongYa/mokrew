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
import { selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';

const flow = 'pptx-45-native-text-flow-and-fit.pptx';
const charts = 'pptx-07-tables-and-charts.pptx';
export const pptxTextResizeFixtures = [flow];
export const pptxChartResizeFixtures = [charts];

const paper = index => `.document-body .slide-surface[data-document-page="${index}"]:not([hidden])`;
const object = id => paper(2) + ` [data-slide-shape="${id}"]`;
const box = id => object(id) + ' > .slide-text-box';
const handle = (id, direction) => object(id) + ` .office-slide-resize-handle[data-direction="${direction}"]`;
const readout = '.office-slide-gesture-readout';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const editMode = '.document-mode[aria-label="编辑"]';
const equalBounds = (a, b) => ['x', 'y', 'width', 'height'].every(key => a[key] === b[key]);
const near = (actual, expected, tolerance = 1) =>
  assert.ok(Math.abs(actual - expected) <= tolerance, JSON.stringify({ actual, expected, tolerance }));

function resizeDriver(context) {
  const { activeDocument, call, evaluate, hit, host, mousePoint, openOffice, resize, ui, until } = context;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const model = async id => (await deck()).slides[1].elements.find(shape => shape.id === id);
  const frame = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  const ready = async () => {
    const { revision } = await status();
    await until(() => evaluate(`${ui(paper(2))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'paint the confirmed editable second slide revision').catch(async cause => {
      const editor = await evaluate(`({
        mode: ${ui('.document-mode')}?.outerHTML,
        page: ${ui(paper(2))}?.dataset,
        pages: [...document.querySelectorAll('.document-body .slide-surface[data-document-page]')].map(paper => [paper.hidden, { ...paper.dataset }]),
        selected: ${ui('.office-nav [aria-current="page"]')}?.outerHTML.slice(0, 300),
        notice: ${ui('#notice')}?.innerText,
      })`);
      throw new Error(JSON.stringify({ revision, editor }), { cause });
    });
    await frame();
  };
  const pageTwo = async () => {
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'settle the editable slide workspace');
    await hit('open the editable second slide', '.office-nav [data-slide-number="2"]');
    await ready();
  };
  const open = async name => {
    await resize(1660, 980);
    await openOffice(name, paper(1));
    await hit('enter the native editor', editMode);
    await pageTwo();
    await hit('fit the entire slide for physical resize handles', '.slide-status-tools button[aria-label="适应整页"]');
    await frame();
  };
  const select = async (id, direction) => {
    await hit('select the authored object ' + id, object(id));
    await until(() => evaluate(`${ui(handle(id, direction))}?.getClientRects().length`), 'display the appropriate edge handle');
  };
  const mouse = (type, point) => call('Input.dispatchMouseEvent', {
    type, ...point, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1,
  });
  const key = async (key, code) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code });
  };
  const start = async (id, direction) => {
    const origin = await mousePoint(handle(id, direction));
    await mouse('mousePressed', origin);
    let endpoint = origin;
    return {
      async move(dx, dy) {
        endpoint = { x: origin.x + dx, y: origin.y + dy };
        await mouse('mouseMoved', endpoint);
      },
      release: () => mouse('mouseReleased', endpoint),
    };
  };
  const history = async (action, id, expected) => {
    await hit(action + ' the native transform', `.office-quick-actions button[aria-label="${action}"]:not(:disabled)`);
    await until(async () => equalBounds((await model(id)).bounds, expected), 'restore the exact original or updated authored bounds');
    await ready();
  };
  const show = async () => {
    await hit('open actual slide show controls', '.document-ribbon [data-office-tab="show"]');
    await hit('play the second slide with the saved objects', '.document-ribbon button[aria-label="从当前页放映"]');
    await until(() => evaluate(`Boolean(${ui(stage)})`), 'show the real playback slide');
  };
  const closeShow = () => hit('leave the actual slide show', '.office-slideshow[open] button[aria-label="关闭"]');
  return { status, deck, model, frame, ready, pageTwo, open, select, key, start, history, show, closeShow };
}

export async function checkPptxTextResizeDesktop(context) {
  const { evaluate, hit, passed, project, reopenSavedOffice, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { status, deck, model, frame, ready, pageTwo, open, select, key, start, show, closeShow } = resizeDriver(context);
  const path = join(project, flow);
  const archive = unzipSync(readFileSync(path));
  const measure = (id, playback = false) => evaluate(`(() => {
    const page = ${ui(playback ? stage : paper(2))};
    const node = page?.querySelector(${JSON.stringify(playback ? `[data-presentation-shape="${id}"]` : `[data-slide-shape="${id}"]`)});
    const text = node?.querySelector(':scope > .slide-text-box');
    if (!text) return;
    const rect = node.getBoundingClientRect(), paper = page.getBoundingClientRect();
    const lines = new Set();
    for (const glyph of text.querySelectorAll('span')) {
      const range = document.createRange();
      range.selectNodeContents(glyph);
      for (const area of range.getClientRects()) if (area.width && area.height) lines.add(Math.round(area.top * 2) / 2);
    }
    return { x: rect.left - paper.left, y: rect.top - paper.top, width: rect.width, height: rect.height,
      pageWidth: paper.width, pageHeight: paper.height, lines: lines.size, scale: Number(text.style.getPropertyValue('--slide-text-scale')),
      fitted: text.dataset.slideTextFit, clipped: text.hasAttribute('data-slide-text-clipped'), text: text.textContent,
      indicator: Boolean(node.querySelector(':scope > .slide-text-overflow:not([hidden])')), overflow: text.scrollHeight - text.clientHeight,
      message: document.querySelector('.office-slide-gesture-readout')?.textContent };
  })()`);
  const traces = [];
  await open(flow);
  const initial = await status();
  const sourceDeck = await deck();
  const originals = Object.fromEntries(await Promise.all(['4', '5', '6'].map(async id => [id, await model(id)])));
  await until(async () => (await measure('4'))?.clipped && (await measure('5'))?.scale < 1 && (await measure('6'))?.fitted === 'shape-autofit',
    'see the three authored strategies before editing');
  const textsUnchanged = async id => {
    const restored = await model(id);
    assert.deepEqual(restored.textBody, originals[id].textBody);
  };
  const perform = async (id, direction, delta, validate) => {
    const before = await model(id);
    const view = await measure(id);
    const cursor = (await status()).cursor;
    const gesture = await start(id, direction);
    let preview;
    try {
      await gesture.move(...delta);
      preview = await until(async () => {
        const report = await measure(id);
        return report?.message && validate(report, view) && report;
      }, 'paint the actual edge resize and its text fit in place').catch(async cause => {
        throw new Error(JSON.stringify({ id, direction, delta, prior: view, now: await measure(id),
          focus: await evaluate('document.activeElement?.outerHTML.slice(0, 400)') }), { cause });
      });
      assert.deepEqual(await model(id), before);
      assert.equal((await status()).cursor, cursor);
      await shot(`pptx-081-${id}-${direction}-fit-preview`);
    } finally { await gesture.release() }
    const after = await until(async () => {
      const shape = await model(id);
      return !equalBounds(shape.bounds, before.bounds) && shape;
    }, 'write the native resize once on release');
    assert.equal((await status()).cursor, cursor + 1);
    await ready();
    const rendered = await measure(id);
    for (const axis of ['x', 'y', 'width', 'height']) near(rendered[axis], preview[axis]);
    assert.equal(rendered.clipped, preview.clipped);
    assert.equal(rendered.fitted, preview.fitted);
    assert.equal(rendered.lines, preview.lines);
    await textsUnchanged(id);
    traces.push({ id, direction, before: before.bounds, after: after.bounds, view, preview, rendered });
    return { before, view, preview, after };
  };
  await select('4', 's');
  const fixed = await measure('4');
  assert.ok(fixed.indicator && fixed.overflow > 15);
  const increase = Math.ceil(fixed.overflow + 28);
  const down = await perform('4', 's', [13, increase], (draft, base) =>
    draft.height > base.height + 15 && !draft.clipped && !draft.indicator && draft.message.includes('不自动适应'));
  near(down.preview.x, fixed.x);
  near(down.preview.y, fixed.y);
  near(down.preview.width, fixed.width);
  assert.equal(down.after.bounds.y, down.before.bounds.y);
  assert.equal(down.after.bounds.width, down.before.bounds.width);
  const up = await perform('4', 'n', [-17, increase + 11], (draft, base) =>
    draft.height < base.height - 25 && draft.clipped && draft.indicator && draft.message.includes('文本被裁切'));
  near(up.preview.width, up.view.width);
  near(up.preview.y + up.preview.height, up.view.y + up.view.height);
  assert.equal(up.after.bounds.y + up.after.bounds.height, up.before.bounds.y + up.before.bounds.height);
  assert.equal(up.after.bounds.width, up.before.bounds.width);

  await select('6', 'w');
  const grown = await perform('6', 'w', [56, 14], (draft, base) => draft.width < base.width - 45
    && draft.lines > base.lines && draft.height > base.height + 10 && !draft.clipped && draft.message.includes('调整形状大小以适应'));
  near(grown.preview.x + grown.preview.width, grown.view.x + grown.view.width);
  near(grown.preview.y, grown.view.y);
  assert.equal(grown.after.bounds.height, grown.before.bounds.height);
  assert.equal(grown.after.bounds.x + grown.after.bounds.width, grown.before.bounds.x + grown.before.bounds.width);

  await select('5', 'e');
  const editor = box('5') + slideTextEditor;
  await evaluate(`${ui(object('5'))}.focus({ preventScroll: true })`);
  await key('F2', 113);
  await until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'open the current text editor before dragging its edge');
  await evaluate(selectSlideText(ui(editor), 1, 7));
  const selected = await evaluate('window.getSelection().toString()');
  assert.ok(selected.trim());
  const selection = () => evaluate(`document.activeElement === ${ui(editor)} && window.getSelection().toString() === ${JSON.stringify(selected)}`);
  const narrower = Math.round((await measure('5')).width * .62);
  const shrinking = await perform('5', 'e', [-narrower, 19], (draft, base) => draft.width < base.width / 2
    && draft.scale < base.scale - .01 && !draft.clipped && draft.message.includes('缩小文字以适应'));
  near(shrinking.preview.x, shrinking.view.x);
  near(shrinking.preview.height, shrinking.view.height);
  assert.equal(shrinking.after.bounds.height, shrinking.before.bounds.height);
  await until(selection, 'retain the original native character selection at its new painted coordinates');
  await shot('pptx-081-selection-after-resize');
  const floating = '#overlays .office-slide-quick-tools[aria-label="幻灯片选区格式栏"]';
  if (await evaluate('Boolean(' + ui(floating) + ')')) {
    await key('Escape', 27);
    await until(() => evaluate(`!${ui(floating)} && document.activeElement === ${ui(editor)}`),
      'dismiss the selection toolbar without losing the focused editor');
    assert.ok(await selection());
  }
  await key('Escape', 27);
  await until(() => evaluate(`!${ui(editor)}`), 'leave the text editor for native history checks');

  for (const [action, sequence, side] of [['撤销', [...traces].reverse(), 'before'], ['重做', traces, 'after']]) {
    for (const { id, [side]: expected } of sequence) {
      await hit(action, `.office-quick-actions button[aria-label="${action}"]:not(:disabled)`);
      await until(async () => equalBounds((await model(id)).bounds, expected), 'replay exactly one native edge resize');
      await ready();
    }
  }
  assert.equal((await status()).cursor, initial.cursor + traces.length);
  const beforeReopen = Object.fromEntries(await Promise.all(['4', '5', '6'].map(async id => [id, await measure(id)])));
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(archive).sort());
  assert.deepEqual(Object.keys(saved).filter(part => !Buffer.from(saved[part]).equals(archive[part])), [sourceDeck.slides[1].partPath]);
  await reopenSavedOffice(flow, '.slide-surface:not([hidden])');
  await hit('inspect the saved text in the native editor', editMode);
  await pageTwo();
  await hit('restore the fit-page zoom after reopening', '.slide-status-tools button[aria-label="适应整页"]');
  await frame();
  const cold = {};
  for (const id of ['4', '5', '6']) {
    await textsUnchanged(id);
    assert.deepEqual((await model(id)).bounds, traces.findLast(step => step.id === id).after);
    cold[id] = await measure(id);
    assert.equal(cold[id].fitted, beforeReopen[id].fitted);
    assert.equal(cold[id].clipped, beforeReopen[id].clipped);
    assert.equal(cold[id].lines, beforeReopen[id].lines);
    near(cold[id].height / cold[id].pageHeight, beforeReopen[id].height / beforeReopen[id].pageHeight, .003);
    near(cold[id].scale, beforeReopen[id].scale, .01);
  }
  await show();
  const playback = {};
  for (const id of ['4', '5', '6']) {
    playback[id] = await until(async () => {
      const report = await measure(id, true);
      return report?.fitted === cold[id].fitted && report.clipped === cold[id].clipped && report;
    }, 'paint the saved text strategy in actual playback');
    assert.equal(playback[id].indicator, false);
    assert.ok(playback[id].text.includes(originals[id].text.trim().slice(0, 8)));
    near(playback[id].width / playback[id].pageWidth, cold[id].width / cold[id].pageWidth, .003);
    near(playback[id].height / playback[id].pageHeight, cold[id].height / cold[id].pageHeight, .003);
  }
  await shot('pptx-081-reopened-resize-playback');
  await closeShow();
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'text-fit-resized-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'text-fit-resize-proof.json'), JSON.stringify({ traces, selected, cold, playback }, null, 2) + '\n');
  }
  passed('PPTX-035 PPTX-081 four local edge handles, all text fit policies, native selection, history and playback');
}

export async function checkPptxChartResizeLimitDesktop(context) {
  const { evaluate, hit, passed, project, reopenSavedOffice, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { status, deck, model, frame, ready, pageTwo, open, select, start, history, show, closeShow } = resizeDriver(context);
  const id = '5', path = join(project, charts);
  const archive = unzipSync(readFileSync(path));
  const metrics = () => evaluate(`(() => {
    const node = ${ui(object(id))}, pane = ${ui(paper(2))};
    const shape = node?.getBoundingClientRect(), page = pane?.getBoundingClientRect();
    return shape && { x: shape.left, width: shape.width, height: shape.height, pageWidth: page.width,
      transform: getComputedStyle(node).transform, label: ${ui(readout)}?.textContent,
      limited: Boolean(${ui(readout + '[data-slide-size-limited]')}) };
  })()`);
  await open(charts);
  const state = await status();
  const original = await model(id);
  assert.equal(original.type, 'chart');
  const source = await deck();
  await select(id, 'e');
  const startView = await metrics();
  let preview;
  let gesture = await start(id, 'e');
  try {
    await gesture.move(-startView.width - 24, 12);
    preview = await until(async () => {
      const value = await metrics();
      return value?.limited && value.width < 1 && value;
    }, 'cross the chart edge and show the native minimum-size limit');
    near(preview.x, startView.x);
    near(preview.height, startView.height);
    assert.equal(preview.transform, startView.transform);
    assert.match(preview.label, /最小尺寸/u);
    assert.deepEqual(await model(id), original);
    assert.equal((await status()).cursor, state.cursor);
    await shot('pptx-038-chart-minimum-preview');
  } finally { await gesture.release() }
  const minimum = await until(async () => {
    const chart = await model(id);
    return chart.bounds.width < 2 && chart;
  }, 'commit a positive minimum width without flipping the chart');
  assert.ok(minimum.bounds.width > 0 && minimum.flipHorizontal === original.flipHorizontal);
  assert.equal(minimum.bounds.x, original.bounds.x);
  await ready();
  await history('撤销', id, original.bounds);
  await history('重做', id, minimum.bounds);
  await history('撤销', id, original.bounds);

  await select(id, 'e');
  gesture = await start(id, 'e');
  try {
    await gesture.move(-startView.width - 24, 0);
    await until(async () => (await metrics())?.limited, 'hit the limit again during a continuous gesture');
    await gesture.move(-115, 0);
    await until(async () => {
      const chart = await metrics();
      return chart && !chart.limited && chart.width < startView.width - 100;
    }, 'moving back across the edge restores an unflipped usable chart before release');
  } finally { await gesture.release() }
  const resized = await until(async () => {
    const chart = await model(id);
    return chart.bounds.width < original.bounds.width && chart.bounds.width > original.bounds.width / 2 && chart;
  }, 'commit the normal positive resized bounds');
  assert.equal(resized.bounds.height, original.bounds.height);
  assert.equal(resized.flipHorizontal, original.flipHorizontal);
  await ready();
  await history('撤销', id, original.bounds);
  await history('重做', id, resized.bounds);
  await saveDocument();
  await reopenSavedOffice(charts, '.slide-surface:not([hidden])');
  assert.deepEqual((await model(id)).bounds, resized.bounds);
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(archive).sort());
  assert.deepEqual(Object.keys(saved).filter(part => !Buffer.from(saved[part]).equals(archive[part])), [source.slides[1].partPath]);
  await hit('return to the saved native chart for playback', editMode);
  await pageTwo();
  await frame();
  await show();
  const shown = await until(() => evaluate(`(() => {
    const page = ${ui(stage)}, target = page?.querySelector('[data-presentation-shape="5"]');
    if (!target?.querySelector('.office-chart')) return;
    const frame = page.getBoundingClientRect(), chart = target.getBoundingClientRect();
    return { width: chart.width / frame.width, x: (chart.left - frame.left) / frame.width,
      transform: getComputedStyle(target).transform };
  })()`), 'measure the unflipped resized chart during actual playback');
  near(shown.width, resized.bounds.width / source.slideSize.width, .001);
  near(shown.x, resized.bounds.x / source.slideSize.width, .001);
  assert.equal(shown.transform, startView.transform);
  await shot('pptx-038-chart-saved-playback');
  await closeShow();
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'chart-resized-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'chart-resize-limit-proof.json'), JSON.stringify({
      preview, original: original.bounds, minimum: minimum.bounds, saved: resized.bounds, shown,
    }, null, 2) + '\n');
  }
  passed('PPTX-038 chart clamp, positive native geometry, continuous recovery, history and saved playback');
}
