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
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const name = 'pptx-65-smartart-node-placement-and-levels.pptx';
export const pptxDiagramStructureFixtures = [name];

export async function checkPptxDiagramNodePaneDesktop(context) {
  const { call, evaluate, hit, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { deck, status, open, edit, tab, tool, history, wait, mouse, nextFrame } = pptxGuideDesktopDriver(context);
  const panel = '.office-properties:not([hidden]) .office-slide-diagram-pane';
  const editText = panel + ' input[aria-label="节点文字"]';
  const inForm = '.form-popover[role="dialog"] form';
  const btn = label => panel + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const paper = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
  const shape = index => paper(index) + ' [data-slide-shape="31"]';
  const row = id => panel + ' button[data-slide-diagram-focus=' + JSON.stringify(id) + ']';
  const marker = (index, id) => shape(index) + ' button[data-slide-diagram-node=' + JSON.stringify(id) + ']';
  const drawing = async index => (await deck()).slides[index - 1].elements.find(item => item.id === '31');
  const read = async index => (await drawing(index)).diagram;
  const node = async (index, label) => (await read(index)).nodes.find(item => item.editable && item.text === label);
  const level = async (index, id) => (await read(index)).hierarchy.find(item => item.id === id);
  const selected = (index, id) => until(() => evaluate(`${ui(marker(index, id))}?.getAttribute('aria-pressed') === 'true'
    && ${ui(row(id))}?.getAttribute('aria-pressed') === 'true'`), 'link the local slide node to its text pane row');
  const choose = async (index, label) => {
    const target = await node(index, label);
    // History can commit before the previous layout's hit buttons are replaced.
    // Click exactly once on the new revision, after geometry is available.
    const revision = String((await status()).revision);
    await until(() => evaluate(`${ui(paper(index))}?.dataset.documentRevision === ${JSON.stringify(revision)}
      && Boolean(${ui(marker(index,target.id))})`), 'paint the latest native diagram node positions');
    await nextFrame();
    await mouseClick(marker(index, target.id));
    await selected(index, target.id);
    return target;
  };
  const nativeKey = async (key, code) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code });
  };
  const type = async (selector, value, replace = false) => {
    await mouseClick(selector);
    if (replace) {
      const base = { key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers: process.platform === 'darwin' ? 4 : 2 };
      await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...base, commands: ['SelectAll'] });
      await call('Input.dispatchKeyEvent', { type: 'keyUp', ...base });
    }
    await call('Input.insertText', { text: value });
  };
  const insert = async (position, label) => {
    await mouseClick(btn('插入节点'));
    await wait(inForm, 'show insertion positions for the current native diagram node');
    await valueOf(inForm + ' select[aria-label="位置"]', position);
    assert.equal(await evaluate(`${ui(inForm + ' select')}.value`), position);
    await type(inForm + ' input[aria-label="节点文字"]', label);
    assert.equal(await evaluate(`${ui(inForm + ' input[aria-label="节点文字"]')}.value`), label);
    await mouseClick(inForm + ' button[type=submit]');
    const submitted = await until(() => evaluate(`!${ui(inForm)} ? { closed: true } : (
      ${ui(inForm + ' .form-popover-error:not([hidden])')}?.textContent && {
        error: ${ui(inForm + ' .form-popover-error:not([hidden])')}.textContent }
    )`), 'finish the actual SmartArt insertion or receive the native reason');
    assert.ok(submitted.closed, JSON.stringify(submitted));
  };
  const navigate = async index => {
    await mouseClick('.office-nav [data-slide-number="' + index + '"]');
    await wait(shape(index), 'paint the requested diagram slide');
  };
  const replay = async (undo, redo) => {
    await history('撤销');
    await until(undo, 'undo the last SmartArt change through native history');
    await history('重做');
    await until(redo, 'redo the last SmartArt change through native history');
  };

  await resize(1780, 1100);
  await open(name);
  const source = readFileSync(join(project, name));
  const layouts = (await deck()).slides.map(item => item.layout.partPath);
  const original = await status();
  const compare = await node(1, 'Compare sensors');
  const pressure = await node(1, 'Pressure log');
  await mouseClick(marker(1, compare.id));
  await tab('图示设计');
  await tool('图示文本窗格');
  await selected(1, compare.id);
  assert.equal(await evaluate(`getComputedStyle(${ui(marker(1, compare.id))}).outlineStyle`), 'dashed');
  await mouseClick(row(pressure.id));
  await selected(1, pressure.id);
  assert.equal(await evaluate(`${ui(editText)}.value`), 'Pressure log');
  await choose(1, 'Compare sensors');
  assert.equal(await evaluate(`${ui(editText)}.value`), 'Compare sensors');
  const initialDiagram = await drawing(1);
  const from = await mousePoint(marker(1, compare.id));
  const to = { x: from.x + 57, y: from.y + 24 };
  await mouse('mousePressed', from);
  await mouse('mouseMoved', to);
  await nextFrame();
  assert.equal(await evaluate(`Boolean(${ui('.office-slide-gesture-readout')})`), false);
  await mouse('mouseReleased', to);
  await nativeKey('ArrowRight',39);
  await nextFrame();
  assert.equal(await evaluate(`getComputedStyle(${ui(marker(1, compare.id))}).backgroundColor`), 'rgba(0, 0, 0, 0)');
  assert.deepEqual((await drawing(1)).bounds, initialDiagram.bounds);
  assert.deepEqual((await read(1)).drawing.map(node => node.bounds), initialDiagram.diagram.drawing.map(node => node.bounds));
  assert.equal((await status()).revision, original.revision);
  await shot('pptx-094-smartart-node-outline-and-text-pane');

  const renamed = 'Compare sensor readings';
  await type(editText, renamed, true);
  assert.ok(await node(1, 'Compare sensors'));
  assert.equal((await status()).cursor, original.cursor);
  await mouseClick(btn('应用节点文字'));
  await until(() => node(1, renamed), 'write the selected semantic node text once');
  await selected(1, compare.id);
  await replay(() => node(1, 'Compare sensors'), () => node(1, renamed));
  await choose(1, renamed);
  await insert('after', 'Collect pressure readings');
  const added = await until(() => node(1, 'Collect pressure readings'), 'write a native process node and update the drawing cache');
  const last = await choose(1, 'Confirm intake');
  await mouseClick(btn('删除节点'));
  await until(async () => !(await node(1, 'Confirm intake')), 'remove only the selected native process node');
  await replay(() => node(1, 'Confirm intake'), async () => !await node(1, 'Confirm intake'));
  assert.deepEqual((await read(1)).labels, ['Pressure log', renamed, 'Collect pressure readings']);
  assert.ok(!(await read(1)).connections.some(edge => edge.sourceId === last.id || edge.destinationId === last.id));

  await navigate(2);
  const rootLevel = (await read(2)).hierarchy[0];
  await choose(2, rootLevel.title);
  assert.equal(await evaluate(`${ui(panel + ' button[aria-label="删除节点"]')}.disabled`), true);
  const gauge = await choose(2, 'Gauge audit');
  const intake = await node(2, 'Intake');
  const flow = await node(2, 'Flow check');
  const initialParent = (await level(2, gauge.id)).parentId;
  assert.ok(initialParent);
  await mouseClick(btn('提升层级'));
  await until(async () => (await level(2, gauge.id))?.parentId === intake.id, 'move the node through the native hierarchy layout');
  await replay(async () => (await level(2, gauge.id))?.parentId === initialParent,
    async () => (await level(2, gauge.id))?.parentId === intake.id);
  await choose(2, 'Gauge log');
  await mouseClick(btn('降低层级'));
  const log = await node(2, 'Gauge log');
  await until(async () => (await level(2, log.id))?.parentId === flow.id, 'let the pane demote a selected hierarchy node');
  await choose(2, 'Gauge audit');
  await insert('child', 'Review gauge readings');
  const child = await until(() => node(2, 'Review gauge readings'), 'write a native hierarchy child with its presentation links');
  assert.equal((await level(2, child.id)).parentId, gauge.id);
  await choose(2, 'Gauge audit');
  await mouseClick(btn('删除节点'));
  await until(async () => !(await node(2, 'Gauge audit')) && (await level(2, child.id))?.parentId === intake.id,
    'remove the selected node and keep its child in the native hierarchy');
  await replay(async () => (await level(2, child.id))?.parentId === gauge.id,
    async () => (await level(2, child.id))?.parentId === intake.id);
  await saveDocument();
  const sourceZip = unzipSync(source);
  const file = join(project,name);
  const savedZip = unzipSync(readFileSync(file));
  const changed = Object.keys(sourceZip).filter(part => !Buffer.from(savedZip[part]).equals(Buffer.from(sourceZip[part])));
  assert.deepEqual(changed.sort(), ['ppt/diagrams/data1.xml', 'ppt/diagrams/data2.xml', 'ppt/diagrams/drawing1.xml', 'ppt/diagrams/drawing2.xml']);
  await reopenSavedOffice(name, '.document-body .slide-surface[data-document-page="1"]');
  assert.deepEqual((await deck()).slides.map(item => item.layout.partPath), layouts);
  assert.equal((await node(1, 'Collect pressure readings')).id, added.id);
  assert.equal((await level(2, child.id)).parentId, intake.id);
  await edit();
  await navigate(1);
  await tab('放映');
  await tool('从当前页放映');
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
  await until(() => evaluate(`${ui(stage)}?.textContent.includes('Collect pressure readings')`), 'render the saved process in the actual audience view');
  assert.equal(await evaluate(`Boolean(${ui(stage + ' [data-slide-diagram-node]')})`), false);
  await mouseClick('.office-slideshow[open] button[aria-label="下一页"]');
  await until(() => evaluate(`${ui(stage)}?.textContent.includes('Review gauge readings')`), 'render the saved hierarchy cache in actual playback');
  await shot('pptx-094-reopened-smartart-audience');
  await hit('close the saved slideshow', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-094-native-diagram-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-094-diagram-pane-proof.json'), JSON.stringify({
      initialDiagram: initialDiagram.bounds, untouchedRevision: original.revision, process: (await read(1)).labels,
      hierarchy: { childId: child.id, preservedParent: intake.id, removed: gauge.id }, changed, layouts,
    }, null, 2) + '\n');
  }
  passed('PPTX-094 local node selection and text pane, constrained drag, native structure and reopened playback');
}

export async function checkPptxDiagramStructureDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host } = context;
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const diagram = page => paper(page) + ' [data-slide-diagram="31"]';
  const button = caption => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';
  const enter = () => hit('edit the presentation', 'button.document-mode[aria-label="编辑"]');
  const select = async page => {
    await hit('select slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
    await hit('select the native diagram on slide ' + page, paper(page) + ' [data-slide-shape="31"]');
    await hit('open the diagram structure controls', '[role=tab][aria-label="图示设计"]');
  };
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const model = async page => (await deck()).slides[page - 1].elements.find(item => item.id === '31').diagram;
  const layoutPoint = (page, label) => evaluate(`Array.from(${ui(diagram(page))}?.querySelectorAll('.slide-text-box') ?? [])
    .find(item => item.textContent.trim() === ${JSON.stringify(label)})?.getBoundingClientRect().toJSON()`);
  const form = async (label, fields) => {
    await hit(label, button(label));
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form');
      for (const [label, value] of Object.entries(${JSON.stringify(fields)})) {
        form.querySelector('[aria-label=' + JSON.stringify(label) + ']').value = value;
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  };

  await resize(1780, 1110);
  await openOffice(name, paper(1));
  await enter();
  await select(1);
  const selected = (await model(1)).nodes.find(item => item.text === 'Compare sensors');
  await form('插入图示节点', { '节点': selected.id, '位置': 'before', '文字': 'Recheck pressure' });
  const expected = ['Pressure log', 'Recheck pressure', 'Compare sensors', 'Confirm intake'];
  assert.deepEqual((await model(1)).labels, expected);
  const cards = await Promise.all(expected.map(label => layoutPoint(1, label)));
  for (const [index, box] of cards.entries()) {
    assert.ok(box?.width > 20);
    if (index > 0) assert.ok(box.x > cards[index - 1].x);
  }
  await shot('checklist-pptx-65-process-insert-before');

  await select(2);
  const initial = (await model(2)).hierarchy;
  const gauge = initial.find(item => item.title === 'Gauge audit');
  const log = initial.find(item => item.title === 'Gauge log');
  const intake = initial.find(item => item.title === 'Intake');
  const flow = initial.find(item => item.title === 'Flow check');
  const auditBefore = await layoutPoint(2, 'Gauge audit');
  const logBefore = await layoutPoint(2, 'Gauge log');
  await form('提升图示节点', { '节点': gauge.id });
  await until(async () => {
    const current = (await model(2)).hierarchy.find(item => item.id === gauge.id);
    const card = await layoutPoint(2, 'Gauge audit');
    return current.parentId === intake.id && current.depth === 4 && card && card.y < auditBefore.y - 10;
  }, 'promoted diagram card moves to a higher semantic and visible level');
  await shot('checklist-pptx-65-hierarchy-promote');
  await form('降低图示节点', { '节点': log.id });
  await until(async () => {
    const current = (await model(2)).hierarchy.find(item => item.id === log.id);
    const card = await layoutPoint(2, 'Gauge log');
    return current.parentId === flow.id && current.depth === 5 && card && card.y > logBefore.y + 10;
  }, 'demoted diagram card moves to a lower semantic and visible level');
  await shot('checklist-pptx-65-hierarchy-demote');
  await saveDocument();

  const file = join(project, name);
  const saved = unzipSync(readFileSync(file));
  for (const part of ['data1', 'drawing1']) assert.match(Buffer.from(saved['ppt/diagrams/' + part + '.xml']).toString(), /Recheck pressure/u);
  assert.match(Buffer.from(saved['ppt/diagrams/data2.xml']).toString(), /<dgm:cxn\b[^>]*srcId="\{FD88FA01-AFA9-40BD-9F9B-E5C1AE2FE99D\}"[^>]*destId="\{EF3BFE3A-5852-4155-9CEF-04A7F37CD8D8\}"/u);
  await reopenSavedOffice(name, '.slide-surface');
  await enter();
  await select(1);
  await until(() => layoutPoint(1, 'Recheck pressure'), 'edited process card appears after reopening from disk');
  assert.deepEqual((await model(1)).labels, expected);
  await shot('checklist-pptx-65-process-insert-cold');
  await select(2);
  await until(() => layoutPoint(2, 'Gauge log'), 'edited hierarchy data reappears after reopening from disk');
  const hierarchy = (await model(2)).hierarchy;
  assert.equal(hierarchy.find(item => item.id === gauge.id).parentId, intake.id);
  assert.equal(hierarchy.find(item => item.id === log.id).parentId, flow.id);
  await shot('checklist-pptx-65-hierarchy-levels-cold');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-65-diagram-structure-desktop-reopened.pptx'));
  }
  passed('PPTX-E214', 'PPTX-E215', 'PPTX-E216');
}
