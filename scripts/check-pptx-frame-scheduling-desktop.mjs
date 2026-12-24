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

const name = 'pptx-18-canvas-geometry-and-groups.pptx';
const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const drawing = page + ' [data-slide-shape="4"]';
const neighbor = page + ' [data-slide-shape="5"]';
const editor = drawing + ' [data-slide-inline-editor]';
const readout = '.office-slide-gesture-readout';
export const pptxFrameSchedulingFixtures = [name];

export function slidePreviewWritesWhileStill({ evaluate, ui }, selector) {
  return evaluate(`new Promise(resolve => {
    const node = ${ui(selector)};
    let writes = 0;
    const observer = new MutationObserver(changes => { writes += changes.length });
    observer.observe(node, { attributes: true, subtree: true, attributeFilter: ['style'] });
    requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(() => {
      writes += observer.takeRecords().length;
      observer.disconnect();
      resolve(writes);
    })));
  })`);
}

export async function checkPptxFrameSchedulingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const presentation = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'workbench',
  })).content.presentation;
  const current = async () => (await presentation()).slides[0].elements.find(shape => shape.id === '4');
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const ready = async () => {
    const { revision } = await status();
    await until(() => evaluate(`${ui(page)}?.dataset.documentRevision === ${JSON.stringify(String(revision))} && Boolean(${ui(drawing)})`),
      'render the active editable slide revision');
  };
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const cursor = async () => (await status()).cursor;
  const raw = (type, point, modifiers = 0) => call('Input.dispatchMouseEvent', {
    type, ...point, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1, modifiers,
  });
  const point = () => evaluate(`(() => {
    const shape = ${ui(drawing)};
    const box = shape.getBoundingClientRect();
    for (const portion of [.18, .28, .72]) {
      const x = box.left + box.width * portion, y = box.top + box.height * .22;
      const target = document.elementFromPoint(x, y);
      if (shape.contains(target) && !target.closest('[data-slide-text-offset], button')) return { x, y };
    }
    throw new Error('Could not hit the drawing interior outside the glyphs');
  })()`);
  const history = label => hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
  const busy = () => evaluate(`Boolean(${ui(readout)}) || Boolean(${ui(drawing)}?.style.translate)`);

  await resize(1640, 980);
  await openOffice(name, page);
  await hit('edit the presentation used for the timing probe', '.document-mode[aria-label="编辑"]');
  await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'finish entering edit mode');
  await ready();
  const model = await current();
  const deck = await presentation();
  const revision = (await status()).revision;
  const baseline = await cursor();
  const start = await point();
  await raw('mousePressed', start);
  await raw('mouseReleased', start);
  await until(() => evaluate(`${ui(drawing)}?.classList.contains('office-active-object')`), 'preselect the drawing before measuring preview traffic');
  await evaluate(`(() => {
    const shape = ${ui(drawing)};
    const paper = ${ui(page)};
    const writes = [];
    const observer = new MutationObserver(records => writes.push(...records.map(record => record.oldValue)));
    observer.observe(shape, { attributes: true, attributeFilter: ['style'], attributeOldValue: true });
    const probe = window.pptxFrameProbe = { writes, shape, paper, disconnect: () => observer.disconnect() };
    window.addEventListener('pointerdown', event => { if (event.isTrusted) probe.pointerId = event.pointerId }, { capture: true, once: true });
  })()`);
  await raw('mousePressed', start);
  const delta = { x: 63, y: 24 };
  const measured = await evaluate(`(() => {
    const probe = window.pptxFrameProbe;
    if (!probe.pointerId) throw new Error('The first drag event must use a real mouse pointer');
    const from = ${JSON.stringify(start)}, delta = ${JSON.stringify(delta)};
    const samples = 40;
    probe.writes.length = 0;
    const initial = probe.shape.style.translate;
    for (let index = 1; index <= samples; index++) {
      window.dispatchEvent(new PointerEvent('pointermove', { pointerId: probe.pointerId, pointerType: 'mouse', buttons: 1,
        altKey: true, clientX: from.x + delta.x * index / samples, clientY: from.y + delta.y * index / samples }));
    }
    const sameTask = probe.shape.style.translate;
    return new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve({
      samples, initial, sameTask, preview: probe.shape.style.translate, writes: probe.writes.length,
      samePage: probe.paper === ${ui(page)},
    }))));
  })()`);
  assert.equal(measured.initial, measured.sameTask);
  assert.equal(measured.writes, 1);
  assert.equal(measured.samePage, true);
  const [previewX, previewY] = measured.preview.split(' ').map(parseFloat);
  assert.ok(Math.abs(previewX - delta.x) < .6 && Math.abs(previewY - delta.y) < .6, JSON.stringify(measured));
  assert.deepEqual((await current()).bounds, model.bounds);
  assert.equal((await status()).revision, revision);
  await shot('pptx-ui-035-coalesced-actual-preview');
  await evaluate(`(() => {
    const probe = window.pptxFrameProbe;
    window.dispatchEvent(new PointerEvent('pointermove', { pointerId: probe.pointerId, pointerType: 'mouse', buttons: 1,
      clientX: ${start.x + 168}, clientY: ${start.y + 80} }));
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    probe.disconnect();
    delete window.pptxFrameProbe;
  })()`);
  await settle();
  assert.equal(await busy(), false);
  await raw('mouseReleased', start);
  assert.deepEqual((await current()).bounds, model.bounds);
  assert.equal(await cursor(), baseline);

  await raw('mousePressed', start);
  const landing = { x: start.x + delta.x, y: start.y + delta.y };
  await raw('mouseMoved', landing, 1);
  await raw('mouseReleased', landing, 1);
  const moved = await until(async () => {
    const candidate = await current();
    return candidate.bounds.x !== model.bounds.x && candidate;
  }, 'commit the endpoint of a real mouse movement');
  assert.equal(await cursor(), baseline + 1);
  await ready();
  await settle();
  assert.equal(await busy(), false);
  const width = await evaluate(`${ui(page)}.getBoundingClientRect().width`);
  assert.ok(Math.abs((moved.bounds.x - model.bounds.x) * width / deck.slideSize.width - delta.x) < 1.5);
  assert.ok(Math.abs((moved.bounds.y - model.bounds.y) * width / deck.slideSize.width - delta.y) < 1.5);
  await history('撤销');
  await until(async () => (await current()).bounds.x === model.bounds.x, 'undo the native mouse move');
  assert.deepEqual((await current()).bounds, model.bounds);
  await history('重做');
  await until(async () => (await current()).bounds.x === moved.bounds.x, 'redo the native mouse move');
  await ready();

  await evaluate(`${ui(drawing)}.focus({ preventScroll: true })`);
  await key('F2', 113);
  await until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'use the on-canvas text editor');
  const typed = (await current()).text;
  const typedRevision = (await status()).revision;
  await evaluate(`(() => {
    const original = window.fetch;
    const witness = { previews: 0, paper: ${ui(page)}, neighbor: ${ui(neighbor)}, restore: () => { window.fetch = original } };
    window.pptxLocalInput = witness;
    window.fetch = (url, init) => {
      const payload = url === '/api/action' && typeof init?.body === 'string' && JSON.parse(init.body);
      if (payload?.action === 'document.preview' && payload.args.view === 'workbench') witness.previews++;
      return original(url, init);
    };
  })()`);
  let input;
  try {
    await call('Input.insertText', { text: '✓' });
    await settle();
    input = await evaluate(`({
      typed: ${ui(editor)}?.textContent, samePage: window.pptxLocalInput.paper === ${ui(page)},
      sameNeighbor: window.pptxLocalInput.neighbor === ${ui(neighbor)}, requested: window.pptxLocalInput.previews,
    })`);
    assert.equal(input.typed, typed + '✓');
    assert.deepEqual({ ...input, typed }, { typed, samePage: true, sameNeighbor: true, requested: 0 });
    assert.equal((await status()).revision, typedRevision);
    assert.equal((await current()).text, typed);
  } finally {
    await evaluate('window.pptxLocalInput.restore(); delete window.pptxLocalInput;');
  }
  await key('Escape', 27);
  await saveDocument();
  await reopenSavedOffice(name, page);
  assert.deepEqual((await current()).bounds, moved.bounds);
  assert.equal((await current()).text, typed);
  const restored = await presentation();
  assert.equal(restored.slides[0].layout.partPath, deck.slides[0].layout.partPath);
  assert.equal(restored.slides[0].master.partPath, deck.slides[0].master.partPath);
  await hit('enter edit mode for the actual stage', '.document-mode[aria-label="编辑"]');
  await hit('open the slideshow controls', '.document-ribbon [role=tab][aria-label="放映"]');
  await hit('play the reopened presentation', '.document-ribbon button[aria-label="从头放映"]');
  const stageShape = '.office-slideshow[open] .office-slideshow-viewport [data-presentation-shape="4"]';
  const stage = await until(() => evaluate(`(() => {
    const shape = ${ui(stageShape)};
    if (!shape) return;
    const paper = shape.closest('.slide-surface').getBoundingClientRect();
    const rect = shape.getBoundingClientRect();
    return { x: (rect.left - paper.left) / paper.width, y: (rect.top - paper.top) / paper.height, text: shape.textContent };
  })()`), 'show the persisted drawing position with no transient preview');
  assert.ok(Math.abs(stage.x - moved.bounds.x / restored.slideSize.width) < .001);
  assert.ok(Math.abs(stage.y - moved.bounds.y / restored.slideSize.height) < .001);
  assert.ok(stage.text.includes(typed));
  await hit('leave the slideshow', '.office-slideshow[open] button[aria-label="关闭"]');

  const beginDrag = async () => {
    await ready();
    const origin = await point();
    await evaluate(`(() => {
      const node = ${ui(drawing)};
      window.addEventListener('pointerdown', event => { window.pptxGesture = { node, pointerId: event.pointerId } },
        { capture: true, once: true });
    })()`);
    await raw('mousePressed', origin);
    await raw('mouseMoved', { x: origin.x + 1, y: origin.y });
    await settle();
    assert.equal(await evaluate('window.pptxGesture.node.hasPointerCapture(window.pptxGesture.pointerId)'), false);
    assert.equal(await busy(), false);
    const inside = { x: origin.x + 40, y: origin.y + 20 };
    await raw('mouseMoved', inside);
    const preview = await until(() => evaluate(`(() => {
      const { node, pointerId } = window.pptxGesture;
      return node.hasPointerCapture(pointerId) && node.style.translate;
    })()`), 'capture only after dragging past the movement threshold');
    return { origin, inside, preview };
  };
  const cleared = label => until(() => evaluate(`(() => {
    const { node, pointerId } = window.pptxGesture;
    return !node.hasPointerCapture(pointerId) && !node.style.translate && !${ui(readout)};
  })()`), label);
  const modeDrag = await beginDrag();
  const outside = { x: await evaluate('innerWidth + 40'), y: modeDrag.inside.y };
  await raw('mouseMoved', outside);
  const outsidePreview = await until(() => evaluate(`(() => {
    const { node, pointerId } = window.pptxGesture;
    return node.hasPointerCapture(pointerId) && node.style.translate !== ${JSON.stringify(modeDrag.preview)} && node.style.translate;
  })()`), 'keep moving the captured drawing outside the viewport');
  const beforeMode = await status();
  await evaluate(`${ui('.document-mode[aria-label="只读"]')}.click()`);
  await until(async () => (await status()).mode === 'read', 'switch mode while the pointer is still down');
  await cleared('release the pointer and roll back the move in reader mode');
  await raw('mouseReleased', outside);
  assert.deepEqual((await current()).bounds, moved.bounds);
  assert.equal((await status()).cursor, beforeMode.cursor);
  await hit('return to edit mode to verify closing with a live drag', '.document-mode[aria-label="编辑"]');
  await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'finish returning to edit mode');
  await toggleMax(false);
  await settle();
  const closeDrag = await beginDrag();
  const beforeClose = await status();
  const title = '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
  await evaluate(`${ui(title + ' ~ .tab-close')}.click()`);
  await until(() => evaluate('!' + ui(title)), 'close the document while the pointer is still down');
  await cleared('release the pointer and clear the preview on document close');
  await raw('mouseReleased', closeDrag.inside);
  await host.runtime.dispatch('document.discard', { id: beforeClose.id });
  await openOffice(name, page);
  assert.notEqual(await activeDocument(), beforeClose.id);
  assert.deepEqual((await current()).bounds, moved.bounds);
  const capture = { slideId: restored.slides[0].id, shapeId: '4', modeDrag, outside, outsidePreview, closeDrag,
    modeRevision: beforeMode.revision, closingRevision: beforeClose.revision };
  if (savedChecklistSamples) {
    copyFileSync(join(project, name), join(savedChecklistSamples, 'frame-scheduling-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'frame-scheduling-proof.json'),
      JSON.stringify({ measured, input, before: model.bounds, after: moved.bounds, stage, capture }, null, 2) + '\n');
  }
  await toggleMax(false);
  passed('PPTX-UI-035 measured pointer-frame coalescing, abort cleanup, local typing and saved native stage');
  passed('PPTX-UI-007 native capture threshold, outside-window preview, mode switch and document close');
}
