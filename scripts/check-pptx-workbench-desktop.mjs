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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const file = 'pptx-14-sections-outline-and-notes.pptx';
const caption = number => ['Opening the calibration window', 'Compare the gate readings', 'Exception drill',
  'Report the observation', 'Confirm the next handoff'][number - 1];
const edited = 'Report the verified observation';
const reader = '.document-reading-controls:not([hidden])';
const pane = '.office-center > .document-body';
const ribbon = '.document-ribbon:not([hidden])';
const footer = '.document-pane .editor-toolbar';
const page = number => pane + ' .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const box = (scope, name) => scope + ' button[aria-label=' + JSON.stringify(name) + ']';
const nav = '.office-nav:not([hidden])';
const row = number => nav + ' [data-slide-number="' + number + '"]';
const field = reader + ' input[aria-label="页码"]';
const liveTab = '[data-view=document] .tab[data-active=true]';
export const pptxWorkbenchFixtures = [file];

// Exercise two Dock moves inside a single renderer task, even on faster machines.
// ResizeObserver can sample the same wide size on either side of this sequence.
async function checkReaderDockRoundTrip({ evaluate, ui, until, savedChecklistSamples }) {
  const measure = `(() => {
    const viewport = ${ui(pane)}, style = getComputedStyle(viewport);
    const available = viewport.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    const slides = [...viewport.querySelectorAll('.document-pages > .slide-surface:not([hidden])')].map(node => {
      const {width, height} = node.getBoundingClientRect();
      return {number: Number(node.dataset.documentPage), width, height};
    });
    return {at: performance.now(), available, slides, scroll: viewport.scrollHeight - viewport.clientHeight,
      current: ${ui(field)}.value, zoom: ${ui(reader + ' input[data-zoom]')}.value,
      continuous: ${ui(box(reader, '连续查看'))}.getAttribute('aria-pressed'),
      widthFit: ${ui(box(reader, '适应宽度'))}.getAttribute('aria-pressed')};
  })()`;
  const snapshots = await evaluate(`(async () => {
    const frames = [];
    const frame = () => new Promise(resolve => requestAnimationFrame(resolve));
    await frame(); await frame();
    const before = ${measure};
    ${ui('[data-window=editor] .dock-nav-menu')}.click();
    ${ui('[role=menuitem][aria-label="取消最大化"]')}.click();
    ${ui(box(reader, '更多阅读工具'))}.click();
    ${ui(box('.slide-view-overflow', '适应整页'))}.click();
    ${ui(box('.slide-view-overflow', '适应宽度'))}.click();
    document.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true}));
    const narrow = ${measure};
    ${ui('[data-window=editor] .dock-nav-menu')}.click();
    ${ui('[role=menuitem][aria-label="最大化"]')}.click();
    const restored = ${measure};
    for (let i = 0; i < 3; i++) {
      const time = await frame();
      frames.push({time, ...${measure}});
    }
    return {before, narrow, restored, frames};
  })()`);
  const fits = state => state.continuous === 'true' && state.widthFit === 'true'
    && state.current === '1' && state.slides.length === 5
    && state.slides.every(({number,width,height}, i) => number === i + 1 && height > 0 && Math.abs(width - state.available) <= 2);
  const { before, narrow, restored, frames } = snapshots;
  try {
    assert.ok(fits(before) && before.scroll > 1_000, 'start with five fitted slides in the wide reader');
    assert.ok(fits(narrow) && narrow.available < before.available, 'fit all five slides to the narrow Dock');
    assert.equal(restored.available, before.available);
    assert.ok(frames[0].time < frames[1].time && frames[1].time < frames[2].time);
    await until(async () => {
      snapshots.final = await evaluate(measure);
      return fits(snapshots.final) && snapshots.final.available === before.available && snapshots.final.scroll > 1_000;
    }, 'refit every continuous slide after narrowing and widening the Dock within one frame');
  } finally {
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-14-reader-dock-geometry.json'),
      JSON.stringify(snapshots, null, 2) + '\n');
    console.log('PPTX reader Dock geometry', JSON.stringify(snapshots));
  }
}

export async function checkPptxWorkbenchDesktop({ activeDocument, call, click, evaluate, hit, host, mouseClick, mousePoint, openOffice,
  passed, project, readable, referenceDraft, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
  toggleMax, tree, ui, until, valueOf, waitForForm }) {
  const filePath = join(project, file);
  const original = readFileSync(filePath);
  const visible = selector => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)');
  const rendered = (number, label = caption(number)) => until(() => evaluate(`(() => {
    const page = ${ui(page(number))};
    return page?.getClientRects().length && page.innerText.includes(${JSON.stringify(label)});
  })()`), 'render the native slide labeled ' + label);
  const readerPage = async number => {
    await until(() => evaluate(ui(field) + '?.value === ' + JSON.stringify(String(number))), 'read the current page ' + number);
    await rendered(number);
  };
  const chooseReaderPage = async number => { await valueOf(field, String(number)); await readerPage(number) };
  const edit = () => hit('enter editor using the lower toolbar', box(footer + ' .editor-tools', '编辑'));
  const part = (selector, label) => until(() => visible(selector), label);
  const sameTab = (id, key) => until(async () => await activeDocument() === id && await evaluate(ui(liveTab) + '.dataset.tabKey') === key,
    'reuse the original presentation document and tab identity');
  const status = id => host.runtime.dispatch('document.status', { id });
  const preview = async id => (await host.runtime.dispatch('document.preview', { id })).content.presentation;

  await resize(1540, 960);
  await openOffice(file, page(1));
  const id = await activeDocument();
  const key = await evaluate(ui(liveTab) + '.dataset.tabKey');
  const { slides } = await preview(id);
  assert.equal(slides.length, 5);
  assert.equal(await evaluate(ui(footer + ' .editor-status .document-format') + '.innerText'), 'PPTX');
  assert.ok(await evaluate(`(() => {
    const type = ${ui(footer + ' .document-format')}.getBoundingClientRect();
    const mode = ${ui(box(footer, '编辑'))}.getBoundingClientRect();
    const tools = ${ui(reader)}.getBoundingClientRect();
    const canvas = ${ui(pane)}.getBoundingClientRect();
    return type.width && mode.width && type.right < mode.left && tools.bottom <= canvas.top + 1 && mode.top >= canvas.bottom - 2;
  })()`));
  await shot('checklist-pptx-14-reader-status-and-top-tools');
  passed('PPTX-U007');

  if (process.env.MOKREW_PPTX_WORKBENCH_SAME_FRAME === '1') {
    await checkReaderDockRoundTrip({ evaluate, ui, until, savedChecklistSamples });
  }
  await toggleMax(false);
  const moreReading = box(reader, '更多阅读工具');
  const readingOptions = '.slide-view-overflow';
  await part(moreReading, 'show compact reader tools in the right-hand Dock');
  assert.ok(await evaluate(`(() => {
    const bar = ${ui(reader)}.getBoundingClientRect();
    const page = ${ui(field)}.getBoundingClientRect();
    const more = ${ui(moreReading)}.getBoundingClientRect();
    return bar.height < 35 && page.right < more.left && more.right <= bar.right;
  })()`), 'page navigation and More fit on one row in the right-hand Dock');
  await mouseClick(moreReading);
  await part(box(readingOptions, '适应整页'), 'reach the original zoom and page view commands from More');
  await mouseClick(box(readingOptions, '适应整页'));
  assert.equal(await evaluate(ui(box(readingOptions, '适应整页')) + '.getAttribute("aria-pressed")'), 'true');
  await mouseClick(box(readingOptions, '适应宽度'));
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await until(() => evaluate('!' + ui(readingOptions)), 'close More before returning to the wide reader');
  await toggleMax(true);
  await part(box(reader, '适应整页'), 'return the view controls to the wide toolbar');

  await hit('show continuous actual presentation pages', box(reader, '连续查看'));
  await chooseReaderPage(1);
  const scroll = await until(async () => {
    const distance = await evaluate(ui(pane) + '.scrollHeight - ' + ui(pane) + '.clientHeight');
    return distance > 1_000 && distance;
  }, 'wait for continuous reader pages to finish sizing');
  assert.ok(scroll > 1_000);
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...await mousePoint(pane), deltaX: 0, deltaY: scroll * 2 });
  await readerPage(5);
  await rendered(5, 'NAVIGATION BRIEFING END');
  await shot('checklist-pptx-14-continuous-last-visible-slide');
  passed('PPTX-V129');

  await hit('show single-page presentation mode', box(reader, '单页查看'));
  await readerPage(5);
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(pane + ' .document-pages > .slide-surface') + ').length'), 1);
  assert.equal(await evaluate(ui(box(reader, '单页查看')) + '.getAttribute("aria-pressed")'), 'true');
  passed('PPTX-U005');
  await mouseClick(box(reader, '上一页'));
  await readerPage(4);
  passed('PPTX-U002');
  await mouseClick(box(reader, '下一页'));
  await readerPage(5);
  assert.equal(await evaluate(ui(reader + ' .pdf-total') + '.textContent.trim()'), '/ 5');
  passed('PPTX-U003', 'PPTX-U006');
  await chooseReaderPage(1);
  await chooseReaderPage(5);
  await rendered(5, 'NAVIGATION BRIEFING END');
  assert.equal(await evaluate(ui(box(reader, '下一页')) + '.disabled'), true);
  passed('PPTX-V130');

  await hit('use the reader’s actual-size control', box(reader, '原始大小'));
  const width = await evaluate(ui(page(5)) + '.getBoundingClientRect().width');
  const zoom = reader + ' input[data-zoom]';
  await valueOf(zoom, '145%');
  await until(async () => Math.abs((await evaluate(ui(page(5)) + '.getBoundingClientRect().width')) / width - 1.45) < .01,
    'resize the actual presentation canvas to the chosen reader zoom');
  assert.equal(await evaluate(ui(zoom) + '.value'), '145%');
  await shot('checklist-pptx-14-reader-zoom');
  passed('PPTX-U004');
  await hit('reset presentation zoom', box(reader, '适应整页'));

  const find = box(reader, '全稿查找');
  await valueOf(reader + ' input[type=search]', caption(4));
  await hit('search from the top reader toolbar', find);
  const result = '[role=menuitem][aria-label="Title 1"]';
  await until(() => evaluate(ui(result) + '?.textContent.includes(' + JSON.stringify(caption(4)) + ')'), 'list the matching native title and excerpt');
  await mouseClick(result);
  await readerPage(4);
  assert.equal(await evaluate('getSelection().toString()'), caption(4));
  passed('PPTX-U001');

  const replacement = { kind: 'presentation.replaceText', slideId: slides[3].id, search: caption(4), replacement: edited };
  const readOnly = await status(id);
  await assert.rejects(() => host.runtime.dispatch('document.command', { id, revision: readOnly.revision, command: replacement }), /只读模式/u);
  assert.equal((await status(id)).revision, readOnly.revision);
  assert.deepEqual(readFileSync(filePath), original);
  await rendered(4);
  passed('PPTX-E019');

  await edit();
  await sameTab(id, key);
  await part(ribbon, 'display the same file’s native edit ribbon');
  await rendered(4);
  assert.equal((await status(id)).mode, 'edit');
  await shot('checklist-pptx-14-same-tab-editor');
  passed('PPTX-E001', 'PPTX-U008');

  await hit('choose the actual thumbnails navigator', box(nav, '缩略图'));
  await part(row(2) + ' .slide-surface .slide-shape', 'paint a native thumbnail alongside the editable document');
  await rendered(4);
  passed('PPTX-E032');
  const section = nav + ' .office-slide-section-title[aria-label="Calibration floor"]';
  await hit('collapse the authored section containing slides one to three', section);
  assert.equal(await evaluate(ui(section) + '.getAttribute("aria-expanded")'), 'false');
  assert.equal(await visible(row(2)), false);
  assert.equal(await visible(row(4)), true);
  await shot('checklist-pptx-14-editor-collapsed-section');
  passed('PPTX-E034');
  await hit('switch the left navigator to Outline', box(nav, '大纲'));
  await part(row(4) + '[aria-label=' + JSON.stringify(caption(4)) + ']', 'show the authored outline title');
  assert.equal(await evaluate('Boolean(' + ui(row(4) + ' .slide-surface') + ')'), false);
  await shot('checklist-pptx-14-editor-outline');
  passed('PPTX-E033');

  await hit('use the Home ribbon to check selection-dependent commands', ribbon + ' [role=tab][aria-label="开始"]');
  const copy = box(ribbon + ' [role=group][aria-label="剪贴板"]', '复制');
  await until(() => evaluate(ui(copy) + '?.disabled === true'), 'disable copying without a current drawing selection');
  const shape = page(4) + ' [data-slide-shape="2"]';
  await mouseClick(shape);
  await until(() => evaluate(ui(copy) + '?.disabled === false'), 'enable copying after selecting the authored drawing');
  await part(shape + '.office-active-object', 'paint the selection of the exact native object');
  passed('PPTX-U011');

  const point = await mousePoint(shape);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'right', buttons: 0, clickCount: 1 });
  const attach = '[role=menuitem][aria-label="添加到会话"]';
  await part(attach, 'show the actual selection context menu for a conversation reference');
  await shot('checklist-pptx-14-native-selection-reference-menu');
  await hit('add the selected drawing to the workspace conversation draft', attach);
  const reference = await until(async () => (await referenceDraft()).find(item => item.kind === 'document' && item.documentId === id),
    'persist a native PPTX selection in the conversation draft');
  assert.equal(reference.excerpt, undefined);
  passed('PPTX-U013');
  assert.deepEqual({ format: reference.anchor.format, slideId: reference.anchor.slideId, shapes: reference.anchor.shapes },
    { format: 'pptx', slideId: slides[3].id, shapes: ['2'] });
  const owner = await status(id);
  assert.equal(reference.revision, owner.revision);
  const agentSession = host.runtime.snapshot().sessions.find(item => item.name === 'Desktop fixture session');
  const workspace = host.runtime.snapshot().workspaces.find(item => item.path === project);
  assert.ok(agentSession && workspace);
  const scope = { workspace: workspace.id, session: agentSession.id };
  const agent = await host.runtime.dispatch('document.open', { ...scope, path: filePath });
  let reply = await host.runtime.dispatch('tool.invoke', { ...scope,
    name: 'document_read', input: { id: agent.id, pptx: { scope: 'shape', slideId: reference.anchor.slideId, shapeId: reference.anchor.shapes[0] } } });
  if (reply.detailResource) reply = JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
  assert.equal(reply.ok, true, reply.text);
  const { content } = JSON.parse(reply.text);
  assert.equal(content.pptx.shape.nodeId, `pptx:shape:${slides[3].id}:2`);
  assert.equal(content.pptx.shape.text, caption(4));
  assert.equal(content.revision, (await host.runtime.dispatch('document.status', { ...scope, id: agent.id })).astRevision);
  await host.runtime.dispatch('document.discard', { ...scope, id: agent.id });
  passed('PPTX-U014');

  const undo = box(ribbon + ' .office-quick-actions', '撤销');
  const redo = box(ribbon + ' .office-quick-actions', '重做');
  const history = async (expectedUndo, expectedRedo) => {
    await until(async () => {
      const value = await status(id);
      return value.canUndo === expectedUndo && value.canRedo === expectedRedo && await evaluate(`
        ${ui(undo)}?.disabled === ${!expectedUndo} && ${ui(redo)}?.disabled === ${!expectedRedo}`);
    }, 'keep quick-action states in sync with the native edit history');
  };
  await history(false, false);
  await hit('make a native text change from the Home ribbon', box(ribbon, '替换文字'));
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const [search, replacement] = form.querySelectorAll('input');
    search.value = ${JSON.stringify(caption(4))};
    replacement.value = ${JSON.stringify(edited)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  await rendered(4, edited);
  await history(true, false);
  await hit('undo that native transaction', undo);
  await rendered(4);
  await history(false, true);
  await hit('redo exactly that native transaction', redo);
  await rendered(4, edited);
  await history(true, false);
  await shot('checklist-pptx-14-editor-history-state');
  passed('PPTX-U010');

  await readable('return to the same presentation in the reader');
  await sameTab(id, key);
  await rendered(4, edited);
  assert.equal((await status(id)).dirty, true);
  assert.deepEqual(readFileSync(filePath), original);
  passed('PPTX-U009');
  await edit();
  await saveDocument();
  const saved = readFileSync(filePath);
  const before = unzipSync(original), after = unzipSync(saved);
  const touched = Object.keys(before).filter(part => !Buffer.from(before[part]).equals(after[part]));
  assert.deepEqual(touched, [slides[3].partPath]);
  await reopenSavedOffice(file, pane + ' .slide-surface:not([hidden])');
  const reopened = await activeDocument();
  await valueOf(field, '4');
  await rendered(4, edited);
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const session = createPptxDocumentSession(filePath, saved);
  try { assert.equal((await session.validateSchema({})).invalidParts, 0); }
  finally { session.close(); }
  const cold = await preview(reopened);
  assert.equal(cold.slides[3].elements.find(item => item.id === '2').text, edited);
  await shot('checklist-pptx-14-workbench-content-cold-reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(filePath, join(savedChecklistSamples, 'pptx-14-workbench-native-cold.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-14-native-workbench-evidence.json'), JSON.stringify({
      before: id, reopened, slideId: slides[3].id, reference, locatedNode: content.pptx.shape.nodeId, touched,
    }, null, 2) + '\n');
  }
  await toggleMax(false);
  const remove = '.composer-attachment[data-reference-kind="document"] > button:last-child';
  if (await visible(remove)) await click(remove);
}
