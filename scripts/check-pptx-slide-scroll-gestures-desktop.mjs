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

const name = 'pptx-10-saved-view-and-guides.pptx';
const viewport = '.office-center > .document-body';
const paper = index => viewport + ` .slide-surface[data-document-page="${index}"]:not([hidden])`;
const shape = paper(1) + ' [data-slide-shape="5"]';
const statusBar = '.slide-status-tools';
const mode = label => statusBar + ` .page-mode-controls button[aria-label="${label}"]`;
const zoom = statusBar + ' input[data-zoom]';
const readout = '.office-slide-gesture-readout';
export const pptxSlideScrollFixtures = [name];

function canvas(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, resize, ui, until, valueOf } = context;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const ready = async () => {
    const { revision } = await status();
    await until(() => evaluate(`${ui(paper(1))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'render the expected native revision');
  };
  const scroll = () => evaluate(`(() => {
    const view = ${ui(viewport)};
    const box = view.getBoundingClientRect();
    const left = box.left + view.clientLeft, top = box.top + view.clientTop;
    return { x: view.scrollLeft, y: view.scrollTop, left, top, width: view.clientWidth, height: view.clientHeight,
      right: left + view.clientWidth, bottom: top + view.clientHeight, outerRight: box.right, outerBottom: box.bottom,
      totalWidth: view.scrollWidth, totalHeight: view.scrollHeight, screen: [innerWidth, innerHeight] };
  })()`);
  const origins = async () => {
    await wheel(-4000, -12000);
    return await until(async () => {
      const port = await scroll();
      return port.x === 0 && port.y === 0 && port;
    }, 'pan the real canvas back to its starting coordinates');
  };
  const frames = (count = 5) => evaluate(`new Promise(resolve => {
    let remaining = ${count};
    function frame() { if (--remaining > 0) requestAnimationFrame(frame); else resolve(true) }
    requestAnimationFrame(frame);
  })`);
  const wheel = async (deltaX, deltaY, modifiers = 0) => {
    const bounds = await scroll();
    await call('Input.dispatchMouseEvent', { type: 'mouseWheel', x: bounds.left + bounds.width * .46,
      y: bounds.top + bounds.height * .39, deltaX, deltaY, modifiers });
  };
  const mouse = (type, point, modifiers = 0) => call('Input.dispatchMouseEvent', {
    type, ...point, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1, modifiers,
  });
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const open = async () => {
    await resize(1560, 925);
    await openOffice(name, paper(1));
    await hit('enter the scrolling specimen in edit mode', '.document-mode[aria-label="编辑"]');
    await ready();
  };
  const size = async percent => {
    await valueOf(zoom, percent + '%');
    await until(() => evaluate(`${ui(zoom)}?.value === '${percent}%' && ${ui(paper(1))}?.getBoundingClientRect().width > 1500`),
      'show the enlarged slide and its actual scroll travel');
    await frames(3);
  };
  return { status, deck, ready, scroll, origins, frames, wheel, mouse, key, open, size };
}

export async function checkPptxSlideScrollControlsDesktop(context) {
  const { evaluate, hit, passed, savedChecklistSamples, shot, ui, until } = context;
  const { status, deck, scroll, origins, frames, wheel, mouse, open, size } = canvas(context);
  const pageStatus = statusBar + ' .page-controls > input[type="number"]';
  const pageNumber = () => evaluate(`[Number(${ui(pageStatus)}.value),
    Number(${ui('.office-nav [data-slide-number][aria-current="page"]')}.dataset.slideNumber)]`);
  const track = (bounds, horizontal) => {
    const visible = horizontal ? bounds.width : bounds.height;
    const content = horizontal ? bounds.totalWidth : bounds.totalHeight;
    const start = horizontal ? bounds.left : bounds.top;
    const stationary = horizontal ? (bounds.bottom + bounds.outerBottom) / 2 : (bounds.right + bounds.outerRight) / 2;
    const thumb = Math.max(26, visible * visible / content);
    const fraction = (horizontal ? bounds.x : bounds.y) / (content - visible);
    const at = offset => horizontal ? { x: start + offset, y: stationary } : { x: stationary, y: start + offset };
    assert.ok(content > visible + 85);
    assert.ok(horizontal ? bounds.outerBottom - bounds.bottom >= 8 : bounds.outerRight - bounds.right >= 8);
    return { beyond: at(visible - 9), center: at((visible - thumb) * fraction + thumb / 2),
      end: at(visible - 3) };
  };
  const trace = async (axis, point) => {
    await evaluate(`(() => {
      const view = ${ui(viewport)};
      const property = ${JSON.stringify(axis === 'x' ? 'scrollLeft' : 'scrollTop')};
      const start = performance.now();
      const offsets = window.slideTrackOffsets = [view[property]];
      function read(now) {
        const value = view[property];
        if (value !== offsets.at(-1)) offsets.push(value);
        if (now - start < 500) requestAnimationFrame(read);
      }
      requestAnimationFrame(read);
    })()`);
    await mouse('mousePressed', point);
    await mouse('mouseReleased', point);
    await until(async () => (await scroll())[axis] > 20, 'move the viewport via the visible scrollbar track');
    await frames(20);
    return evaluate('window.slideTrackOffsets');
  };

  await open();
  const before = await status();
  const original = await deck();
  await size(185);
  const origin = await origins();
  await wheel(0, 125, 8);
  const shift = await until(async () => {
    const bounds = await scroll();
    return bounds.x > 80 && bounds.y === origin.y && bounds;
  }, 'map Shift and the physical vertical wheel to horizontal travel').catch(async cause => {
    throw new Error(JSON.stringify({ origin, after: await scroll() }), { cause });
  });
  assert.deepEqual(await pageNumber(), [1, 1]);
  await origins();
  const horizontal = track(await scroll(), true);
  const trackX = await trace('x', horizontal.beyond);
  assert.ok(trackX.length >= 3 && trackX.slice(1).every((value, index) => value > trackX[index]), JSON.stringify(trackX));
  assert.equal((await scroll()).y, 0);
  await origins();
  const xThumb = track(await scroll(), true);
  await mouse('mousePressed', xThumb.center);
  await mouse('mouseMoved', { x: xThumb.center.x + (xThumb.end.x - xThumb.center.x) * .54, y: xThumb.center.y });
  const heldX = await until(async () => (await scroll()).x, 'drag the horizontal scrollbar thumb');
  await mouse('mouseMoved', xThumb.end);
  await mouse('mouseReleased', xThumb.end);
  const endX = await until(async () => {
    const view = await scroll();
    return view.x >= view.totalWidth - view.width - 2 && view;
  }, 'the horizontal thumb reaches the document end');
  assert.ok(endX.x > heldX);
  assert.equal(endX.y, 0);
  assert.deepEqual(await pageNumber(), [1, 1]);

  await hit('show all native slides continuously', mode('连续查看'));
  await until(() => evaluate(`${ui(mode('连续查看'))}?.getAttribute('aria-pressed') === 'true'`), 'activate the continuous slide layout');
  const multiStart = await origins();
  const trackY = await trace('y', track(multiStart, false).beyond);
  assert.ok(trackY.length >= 3 && trackY.slice(1).every((value, index) => value > trackY[index]), JSON.stringify(trackY));
  assert.equal((await scroll()).x, 0);
  await origins();
  const yThumb = track(await scroll(), false);
  await mouse('mousePressed', yThumb.center);
  await mouse('mouseMoved', { x: yThumb.center.x, y: yThumb.center.y + (yThumb.end.y - yThumb.center.y) * .48 });
  const heldY = await until(async () => {
    const view = await scroll();
    const page = await pageNumber();
    return page[0] === 2 && page[1] === 2 && view;
  }, 'moving the vertical thumb updates both the page field and thumbnail while held');
  await mouse('mouseMoved', yThumb.end);
  await mouse('mouseReleased', yThumb.end);
  const endY = await until(async () => {
    const bounds = await scroll();
    const page = await pageNumber();
    return page.every(value => value === original.slides.length)
      && bounds.y >= bounds.totalHeight - bounds.height - 2 && bounds;
  }, 'the vertical thumb and the last slide agree at the end');
  assert.ok(endY.y > heldY.y);
  assert.equal(endY.x, 0);
  await shot('pptx-ui-010-native-scrollbar-page-at-end');
  assert.deepEqual(await deck(), original);
  assert.equal((await status()).revision, before.revision);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'slide-scroll-controls-proof.json'),
    JSON.stringify({ origin, shift, horizontal: { trackX, heldX, endX }, vertical: { trackY, heldY, endY }, finalPage: await pageNumber() }, null, 2) + '\n');
  passed('PPTX-UI-010 native tracks, scrollbar thumbs, Shift wheel and continuous page selection');
}

export async function checkPptxSlideEdgeDragDesktop(context) {
  const { evaluate, hit, passed, project, reopenSavedOffice, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { status, deck, ready, scroll, origins, frames, mouse, key, open, size } = canvas(context);
  const path = join(project, name);
  const beforePackage = unzipSync(readFileSync(path));
  const originalShape = async () => (await deck()).slides[0].elements.find(item => item.id === '5');
  const quiet = async () => {
    await frames(6);
    return await scroll();
  };
  const selected = () => evaluate(`Boolean(${ui(shape + '.office-active-object')})`);
  const rects = () => evaluate(`({
    page: ${ui(paper(1))}.getBoundingClientRect().toJSON(), item: ${ui(shape)}.getBoundingClientRect().toJSON(),
    navScroll: ${ui('.office-nav')}.scrollTop, translate: ${ui(shape)}.style.translate,
  })`);
  const where = async () => {
    const port = await scroll();
    return evaluate(`(() => {
      const node = ${ui(shape)}, rect = node.getBoundingClientRect();
      const left = Math.max(rect.left + 3, ${port.left} + 3), right = Math.min(rect.right - 3, ${port.right} - 3);
      const top = Math.max(rect.top + 3, ${port.top} + 3), bottom = Math.min(rect.bottom - 3, ${port.bottom} - 3);
      for (const row of [.2, .4, .8]) for (const column of [.3, .7]) {
        const x = left + (right - left) * column, y = top + (bottom - top) * row;
        const target = document.elementFromPoint(x, y);
        if (node.contains(target) && !target.closest('[data-slide-text-offset], button')) return {x, y};
      }
      throw new Error('No visible point on the authored drawing: ' + JSON.stringify(rect.toJSON()));
    })()`);
  };
  const edge = (view, reverse = false) => reverse ? { x: view.left + 7, y: view.top + 9 } : { x: view.right - 8, y: view.bottom - 9 };
  const atRest = async previous => {
    const resting = await quiet();
    assert.deepEqual([resting.x, resting.y], [previous.x, previous.y]);
  };
  const revisionIs = async revision => assert.equal((await status()).revision, revision);
  const checkOffset = (from, to, before, after) => {
    const errors = [after.item.left - before.item.left - (to.x - from.x),
      after.item.top - before.item.top - (to.y - from.y)];
    assert.ok(errors.every(value => Math.abs(value) <= 1), JSON.stringify({ errors, before, after }));
    return errors;
  };

  await open();
  const baseline = await status();
  const base = await deck();
  const original = await originalShape();
  await size(190);
  let starting = await origins();
  const initialPoint = await where();
  await mouse('mousePressed', initialPoint);
  await mouse('mouseReleased', initialPoint);
  await until(selected, 'select the object for its move border and handles');

  const canceledStart = await where();
  await mouse('mousePressed', canceledStart);
  await mouse('mouseMoved', edge(starting), 1);
  await until(async () => (await scroll()).x > 55, 'begin scrolling during a drag before switching views');
  await hit('change the active canvas to continuous view during the held move', mode('连续查看'));
  await until(() => evaluate(`${ui(mode('连续查看'))}?.getAttribute('aria-pressed') === 'true'
    && !${ui(readout)} && !${ui(shape)}?.style.translate`), 'cancel the old move on the same slide when its view changes');
  const switched = await quiet();
  await atRest(switched);
  await mouse('mouseReleased', edge(starting), 1);
  await revisionIs(baseline.revision);
  assert.deepEqual((await originalShape()).bounds, original.bounds);
  await hit('return to single-slide editing', mode('单页查看'));
  await until(() => evaluate(`${ui(mode('单页查看'))}?.getAttribute('aria-pressed') === 'true'`), 'restore the single-slide viewport');

  starting = await origins();
  const from = await where();
  const before = await rects();
  const to = edge(starting);
  await evaluate(`window.addEventListener('pointerup', event => {
    const pane = ${ui(viewport)};
    window.slideEdgeRelease = { x: event.clientX, y: event.clientY, scrollX: pane.scrollLeft, scrollY: pane.scrollTop,
      page: ${ui(paper(1))}.getBoundingClientRect().toJSON() };
  }, { capture: true, once: true })`);
  await mouse('mousePressed', from);
  await atRest(starting);
  await mouse('mouseMoved', to, 1);
  const held = await until(async () => {
    const port = await scroll();
    return port.x >= starting.x + 90 && port.y >= starting.y + 90 && port;
  }, 'pan the actual canvas in both directions while the pointer rests inside its corner');
  const panned = await rects();
  assert.ok(panned.translate);
  const grabErrors = checkOffset(from, to, before, panned);
  assert.equal(panned.navScroll, before.navScroll);
  await revisionIs(baseline.revision);
  assert.deepEqual((await originalShape()).bounds, original.bounds);
  await shot('pptx-ui-011-canvas-object-held-at-edge');

  const center = { x: to.x - 163, y: to.y - 107 };
  await mouse('mouseMoved', center, 1);
  const offEdge = await quiet();
  await atRest(offEdge);
  checkOffset(from, center, before, await rects());
  await mouse('mouseMoved', to, 1);
  await until(async () => (await scroll()).x > offEdge.x + 45, 'resume scrolling after re-entering the edge');
  await mouse('mouseReleased', to, 1);
  const release = await evaluate('window.slideEdgeRelease');
  assert.ok(release.scrollX > offEdge.x);
  const moved = await until(async () => {
    const drawing = await originalShape();
    return drawing.bounds.x !== original.bounds.x && drawing;
  }, 'commit the drop in native coordinates after edge scrolling');
  await ready();
  const afterRelease = await quiet();
  await atRest(afterRelease);
  assert.equal((await status()).cursor, baseline.cursor + 1);
  const predicted = {
    x: original.bounds.x + (release.x - from.x - release.page.left + before.page.left) * base.slideSize.width / before.page.width,
    y: original.bounds.y + (release.y - from.y - release.page.top + before.page.top) * base.slideSize.height / before.page.height,
  };
  for (const axis of ['x', 'y']) assert.ok(Math.abs(predicted[axis] - moved.bounds[axis]) <= 2, JSON.stringify({ predicted, moved: moved.bounds }));
  for (const dimension of ['width', 'height']) assert.equal(moved.bounds[dimension], original.bounds[dimension]);

  const movedRevision = (await status()).revision;
  const fromMoved = await where();
  const reverse = edge(afterRelease, true);
  await mouse('mousePressed', fromMoved);
  await mouse('mouseMoved', reverse, 1);
  await until(async () => {
    const port = await scroll();
    return port.x < afterRelease.x - 36 && port.y < afterRelease.y - 36;
  }, 'pan upward and left during a second held gesture');
  await key('Escape', 27);
  await until(() => evaluate(`!${ui(readout)} && !${ui(shape)}.style.translate`), 'discard the second dragging preview');
  const canceled = await quiet();
  await atRest(canceled);
  await mouse('mouseReleased', reverse, 1);
  await revisionIs(movedRevision);
  assert.deepEqual((await originalShape()).bounds, moved.bounds);

  for (const [label, geometry] of [['撤销', original.bounds], ['重做', moved.bounds]]) {
    await hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
    await until(async () => JSON.stringify((await originalShape()).bounds) === JSON.stringify(geometry), 'restore the exact native geometry');
    await ready();
    await until(selected, 'preserve the selected object after replaying the move');
  }
  await saveDocument();
  await reopenSavedOffice(name, paper(1));
  assert.deepEqual((await originalShape()).bounds, moved.bounds);
  const archive = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(archive).sort(), Object.keys(beforePackage).sort());
  const changed = Object.keys(archive).filter(part => !Buffer.from(archive[part]).equals(beforePackage[part]));
  assert.deepEqual(changed, [base.slides[0].partPath]);
  await hit('edit the reopened slide for actual playback', '.document-mode[aria-label="编辑"]');
  await ready();
  await hit('open slideshow controls', '.document-ribbon [data-office-tab="show"]');
  await hit('play the first slide with the moved drawing', '.document-ribbon button[aria-label="从头放映"]');
  const screen = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
  const stage = await until(() => evaluate(`(() => {
    const view = ${ui(screen)};
    const target = view?.querySelector('[data-presentation-shape="5"]');
    if (!target) return;
    const page = view.getBoundingClientRect(), item = target.getBoundingClientRect();
    return { x: (item.left - page.left) / page.width, y: (item.top - page.top) / page.height };
  })()`), 'measure the saved object on the actual playback stage');
  assert.ok(Math.abs(stage.x - moved.bounds.x / base.slideSize.width) < .001);
  assert.ok(Math.abs(stage.y - moved.bounds.y / base.slideSize.height) < .001);
  await shot('pptx-ui-011-edge-drag-saved-stage');
  await hit('close the actual slideshow', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'edge-drag-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'slide-edge-drag-proof.json'), JSON.stringify({
      starting, held, grabErrors, offEdge, release, afterRelease, canceled, switched,
      before: original.bounds, after: moved.bounds, predicted, changed, stage,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-011 PPTX-041 edge panning, fixed grab point, lifecycle and native move history');
}
