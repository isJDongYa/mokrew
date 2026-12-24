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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const folder = '__echoink_document_fixtures__/pptx/regressions/navigation';
const fixture = 'e519-fixed-and-relative-slide-jumps.pptx';
export const pptxSlideJumpFixtures = ['regressions/navigation/' + fixture];
const slide = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const tab = '.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]';
const row = index => '.office-nav [data-slide-number="' + index + '"]';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const titles = { 256:'Source control desk', 257:'Handoff record', 258:'Source-only appendix' };
const checked = ['PPTX-E047', 'PPTX-E519'];

export async function checkPptxSlideJumpsDesktop(context) {
  const { activeDocument, call, cdpEvent, evaluate, hit, host, mediaFixture, mouseClick, mousePoint, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until } = context;
  const metadata = JSON.parse(readFileSync(join(mediaFixture, folder, 'fixed-and-relative-slide-jumps.json'), 'utf8'));
  const starting = metadata.originOrder;
  const moved = metadata.orderAfterMovingSecondToLast;
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const ids = deck => deck.slides.map(page => page.id);
  const signature = deck => metadata.actions.map(action => {
    const source = deck.slides.find(slide => slide.id === action.sourceId);
    const current = source.elements.find(element => element.id === action.nodeId).clickAction;
    if (action.type === 'fixed') {
      const target = deck.slides.find(slide => slide.id === action.targetId);
      assert.deepEqual([current.kind, current.target, current.relationshipId], ['slide', target.partPath, action.nativeRelationship]);
    } else {
      assert.deepEqual([current.kind, current.jump], ['relative', action.xmlAction === 'nextslide' ? 'nextSlide' : 'previousSlide']);
    }
    return { sourceId:source.id, shapeId:action.nodeId, ...current };
  });
  const edit = () => hit('enter PowerPoint edit mode', '.document-mode[aria-label="编辑"]');
  const seen = (selector, key) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(titles[key]) + ')'),
    'render the unchanged drawing title for native slide ' + key);
  const observations = {};
  function ensureSlide(id) {
    return until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(id) + ' && '
      + ui(stage) + '?.textContent.includes(' + JSON.stringify(titles[id]) + ')'), 'present actual native slide ' + id);
  }
  async function play(label, order) {
    const [first, second] = order;
    await hit('show the presentation controls', tab);
    await hit('present from the first current slide', '.document-ribbon:not([hidden]) button[aria-label="从头放映"]');
    await ensureSlide(first);
    const trace = [];
    const jump = async (shapeId, target) => {
      await mouseClick(stage + ' [role=link][data-presentation-shape="' + shapeId + '"]');
      await ensureSlide(target);
      trace.push({ shapeId, target, ordinal:await evaluate(ui(show + ' .office-slideshow-controls > span') + '.textContent') });
    };
    await jump('4', '257');
    await jump('7', order[order.indexOf('257') - 1]);
    if (second === '258') {
      await jump('4', '257');
      await shot('checklist-pptx-e519-fixed-' + label);
      await jump('4', '256');
    }
    await jump('7', second);
    await shot('checklist-pptx-e519-relative-' + label);
    assert.equal(trace.at(-1).ordinal, '2 / 3');
    assert.equal(trace[0].ordinal, (second === '257' ? '2' : '3') + ' / 3');
    observations[label] = trace;
    await hit('close the slideshow', show + ' button[aria-label="关闭"]');
    await until(() => evaluate('!' + ui(show)), 'return from the current slideshow to the actual slide editor');
  }

  const file = join(project, fixture);
  const sourceBytes = readFileSync(file);
  const before = unzipSync(sourceBytes);
  await resize(1540, 980);
  await openOffice(fixture, slide(1));
  await seen(slide(1), '256');
  const initial = await read();
  const actions = signature(initial);
  assert.deepEqual(ids(initial), starting);
  await edit();
  await play('source', starting);

  await hit('select the slide about to be dragged', row(2));
  await seen(slide(2), '257');
  const beforeDelete=await status();
  await evaluate(ui(row(2))+'.focus({preventScroll:true})');
  assert.equal(await evaluate('document.activeElement==='+ui(row(2))),true);
  for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent', {
    type, key:'Backspace', code:'Backspace', windowsVirtualKeyCode:8,
  });
  const notice=await until(()=>evaluate('(() => {const n='+ui('#notice')+'?.textContent;return n?.includes("incoming slide action")&&n})()'),
    'explain the live hyperlink blocking deletion of slide 257').catch(async error => {
      throw new Error(JSON.stringify({notice:await evaluate(ui('#notice')+'?.textContent'),order:ids(await read())}),{cause:error});
    });
  assert.equal((await status()).revision,beforeDelete.revision);
  assert.deepEqual(ids(await read()),starting);
  assert.deepEqual(signature(await read()),actions);
  observations.deletion={notice,untouched:true};
  await shot('pptx-jump-blocked-target-deletion');
  await until(() => evaluate(ui(row(2)) + '?.draggable === true && ' + ui(row(3)) + '?.draggable === true'),
    'both visible slide thumbnails accept native dragging');
  const beforeDrag = await status();
  const from = await mousePoint(row(2));
  const to = await evaluate(`(() => {
    const box = ${ui(row(3))}.getBoundingClientRect();
    return { x: box.left + box.width / 2, y: box.top + box.height * .75 };
  })()`);
  await evaluate(`(() => {
    window.pptxDragEvents = [];
    const navigation = document.querySelector('.office-nav');
    for (const type of ['dragstart', 'dragover', 'drop', 'dragend']) navigation.addEventListener(type, event => {
      const row = event.target.closest('.office-nav-item[data-slide-number]');
      window.pptxDragEvents.push({type:event.type, trusted:event.isTrusted, page:row?.dataset.slideNumber, drop:row?.dataset.slideDrop});
    }, true);
  })()`);
  await call('Input.setInterceptDrags', { enabled:true });
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...from });
  await call('Input.dispatchMouseEvent', { type:'mousePressed', ...from, button:'left', buttons:1, clickCount:1 });
  let dragPayload;
  try {
    // Use the captured Chromium drag data so the browser runs the real HTML drag sequence.
    const [intercepted] = await Promise.all([
      cdpEvent('Input.dragIntercepted'),
      call('Input.dispatchMouseEvent', { type:'mouseMoved', x:from.x, y:from.y + 12, button:'left', buttons:1 }),
    ]);
    dragPayload = intercepted.data;
    assert.ok(dragPayload.items.some(item => item.mimeType === 'application/x-mokrew-pptx-slide' && item.data === titles['257']));
    await call('Input.dispatchDragEvent', { type:'dragEnter', ...to, data:dragPayload });
    await call('Input.dispatchDragEvent', { type:'dragOver', ...to, data:dragPayload });
    await until(() => evaluate(ui(row(3)) + '?.dataset.slideDrop === "after"'), 'the native thumbnail displays its after-drop indicator');
    await shot('checklist-pptx-e047-native-thumbnail-drag');
    await call('Input.dispatchDragEvent', { type:'drop', ...to, data:dragPayload });
    dragPayload = undefined;
  } catch (error) {
    if (dragPayload) await call('Input.dispatchDragEvent', { type:'dragCancel', ...to, data:dragPayload });
    throw new Error(error.message + ' ' + JSON.stringify(await evaluate('window.pptxDragEvents')), { cause:error });
  } finally {
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...to, button:'left', clickCount:1 });
    await call('Input.setInterceptDrags', { enabled:false });
  }
  await until(async () => JSON.stringify(ids(await read())) === JSON.stringify(moved), 'the drag moves the native slide AST');
  const drag = await evaluate('window.pptxDragEvents');
  assert.ok(drag.some(event => event.type === 'dragstart' && event.trusted && event.page === '2'), JSON.stringify(drag));
  assert.ok(drag.some(event => event.type === 'drop' && event.trusted && event.page === '3'), JSON.stringify(drag));
  assert.equal((await status()).cursor, beforeDrag.cursor + 1);
  await seen(slide(3), '257');
  await until(() => evaluate(ui(row(3)) + '?.getAttribute("aria-current") === "page"'), 'the selected thumbnail follows its native slide identity');
  for (const [label, expected, active] of [['撤销', starting, 2], ['重做', moved, 3]]) {
    await hit('apply native slide reorder history', '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
    await until(async () => JSON.stringify(ids(await read())) === JSON.stringify(expected), 'restore the exact native slide order');
    await seen(slide(active), '257');
    await until(() => evaluate(ui(row(active)) + '?.getAttribute("aria-current") === "page"'), 'keep the moved slide active across history');
  }
  observations.drag = drag;
  assert.deepEqual(readFileSync(file), sourceBytes, 'the unsaved revision is only in the snapshot');
  assert.deepEqual(signature(await read()), actions);
  await play('unsaved', moved);
  await saveDocument();
  const saved = readFileSync(file);
  const after = unzipSync(saved);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  const changed = Object.keys(after).filter(part => !Buffer.from(after[part]).equals(before[part]));
  assert.deepEqual(changed, ['ppt/presentation.xml'], 'compiling the order only retains all native click parts and relationship targets');
  await reopenSavedOffice(fixture, slide(1));
  const cold = await read();
  assert.deepEqual(ids(cold), moved);
  assert.deepEqual(signature(cold), actions);
  await edit();
  await play('reopened', moved);
  assert.deepEqual(observations.reopened, observations.unsaved);
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  for (const [label, bytes, order] of [['source',sourceBytes,starting],['reopened',saved,moved]]) {
    const standalone = createPptxDocumentSession(file, bytes);
    try {
      const schema = await standalone.validateSchema({});
      assert.ok(schema.checkedParts > 0);
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
      assert.deepEqual(ids(standalone.ast().presentation), order);
      assert.deepEqual(signature(standalone.ast().presentation), actions);
      assert.deepEqual(standalone.serialize(), bytes);
      observations[label + 'Schema'] = { checkedParts:schema.checkedParts, invalidParts:schema.invalidParts };
    } finally { standalone.close() }
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    writeFileSync(join(savedChecklistSamples, fixture), saved);
    writeFileSync(join(savedChecklistSamples, 'pptx-slide-move-jump-proof.json'),
      JSON.stringify({ originalOrder:starting, savedOrder:moved, changedParts:changed, actions, observations }, null, 2) + '\n');
  }
  passed(...checked);
  await toggleMax(false);
}
