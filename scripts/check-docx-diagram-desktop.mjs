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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const diagramFixtures = ['docx-55-canal-operation-smartart.docx'];

export async function checkDocxDiagram({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, mouseClick, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, ui, activeDocument, host }) {
  const [name] = diagramFixtures;
  const paper = '.document-body .office-page';
  const graphic = paper + ' .word-diagram';
  const selected = graphic + '[data-word-diagram="1"]';
  const source = join(project, name);
  const before = unzipSync(readFileSync(source));
  const cachePart = 'word/diagrams/drawing1.xml';
  const original = ['Intake check', 'Prior review', 'Dispatch'];
  const corrected = ['Intake check', 'Gate review', 'Dispatch'];
  const added = [...corrected, 'Archive reading'];

  async function rendered(text) {
    await until(() => evaluate(`(() => {
      const graphic = ${ui(graphic)};
      if (!graphic || graphic.getBoundingClientRect().width < 100) return false;
      const expected = ${JSON.stringify(text)};
      const shapes = [...graphic.querySelectorAll('.word-diagram-shape')];
      if (shapes.length !== expected.length + 1 || shapes[0].dataset.geometry !== 'rightArrow'
        || !shapes.slice(1).every(shape => shape.dataset.geometry === 'roundRect')) return false;
      if (shapes.some(shape => getComputedStyle(shape).backgroundColor === 'rgba(0, 0, 0, 0)' || shape.getBoundingClientRect().width < 20)) return false;
      if (getComputedStyle(shapes[0]).backgroundColor === getComputedStyle(shapes[1]).backgroundColor) return false;
      const labels = [...graphic.querySelectorAll('.word-diagram-label')];
      return labels.length === expected.length && labels.every((label, index) =>
        label.textContent === expected[index] && label.getBoundingClientRect().width > 20 && getComputedStyle(label).color === 'rgb(255, 255, 255)');
    })()`), 'render the native SmartArt drawing and its labels');
  }

  async function edit() {
    await hit('switch to the native SmartArt editor', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui(selected) + ')'), 'find the native SmartArt drawing');
    await evaluate(ui(selected) + '.scrollIntoView({ block: "center" })');
    await mouseClick(selected);
    await hit('open the contextual SmartArt ribbon', '[role=tab][aria-label="SmartArt 设计"]');
  }

  await resize(1600, 1000);
  await openOffice(name, paper);
  await rendered(original);
  assert.match(await evaluate(ui(graphic) + '.getAttribute("aria-label")'), /Inspection, gate review, and final dispatch/u);
  await shot('docx-39-smartart-original');
  await edit();
  await hit('refresh the native SmartArt cache', 'button[aria-label="刷新图形"]:not(:disabled)');
  await rendered(corrected);
  await saveDocument();
  const saved = unzipSync(readFileSync(source));
  assert.equal(Buffer.from(saved[cachePart]).toString().includes('Prior review'), false);
  assert.match(Buffer.from(saved[cachePart]).toString(), /<a:t>Gate review<\/a:t>/u);
  for (const part of ['word/diagrams/data1.xml', 'word/diagrams/layout1.xml', 'word/diagrams/quickStyle1.xml', 'word/_rels/document.xml.rels']) {
    assert.deepEqual(saved[part], before[part]);
  }
  await reopenSavedOffice(name, paper);
  await rendered(corrected);
  await shot('docx-39-smartart-saved-and-reopened');
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, 'docx-55-smartart-refreshed.docx'));
  passed('DOCX-P257', 'DOCX-P258', 'DOCX-R057', 'DOCX-E192');

  await edit();
  await hit('open insert process node form', 'button[aria-label="添加节点"]:not(:disabled)');
  const field = '.form-popover input[aria-label="节点文字"]';
  await until(() => evaluate('Boolean(' + ui(field) + ')'), 'display the process node input');
  await valueOf(field, added.at(-1));
  await click('.form-popover form button[type=submit]');
  await waitForForm();
  await rendered(added);
  await saveDocument();
  const withNode = unzipSync(readFileSync(source));
  for (const part of ['word/diagrams/data1.xml', cachePart]) {
    assert.match(Buffer.from(withNode[part]).toString(), /<a:t>Archive reading<\/a:t>/u);
  }
  assert.deepEqual(withNode['word/diagrams/layout1.xml'], before['word/diagrams/layout1.xml']);
  await reopenSavedOffice(name, paper);
  await rendered(added);
  await shot('docx-39-smartart-added-native-step');
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, 'docx-55-smartart-node-added.docx'));
  passed('DOCX-E190');

  await edit();
  const id = await activeDocument();
  const word = (await host.runtime.dispatch('document.preview', { id })).content.word;
  const drawing = word.blocks.find(block => block.drawingKind === 'diagram');
  const gate = drawing.diagram.nodes.find(node => node.text === corrected[1]);
  const edited = ['Intake check', 'Valve review', 'Dispatch', 'Archive reading'];
  const editedInsideFrame = () => evaluate(`(() => {
    const label = Array.from(${ui(graphic)}?.querySelectorAll('.word-diagram-label') ?? [])
      .find(node => node.textContent === ${JSON.stringify(edited[1])});
    if (!label) return false;
    const frame = label.getBoundingClientRect();
    const range = document.createRange();
    range.selectNodeContents(label);
    const lines = Array.from(range.getClientRects());
    return lines.length > 0 && lines.every(line => line.top >= frame.top && line.bottom <= frame.bottom
      && line.left >= frame.left && line.right <= frame.right);
  })()`);
  const presentation = drawing.diagram.nodes.find(node => node.presentationAssociationId === gate.id);
  const label = selected + ' [data-diagram-model="' + (presentation?.id ?? gate.id) + '"] .word-diagram-label';
  await mouseClick(label);
  await until(() => evaluate(ui(selected) + '.dataset.wordDiagramNode === ' + JSON.stringify(gate.id)), 'resolve the selected presentation node');
  await hit('edit the selected process node', 'button[aria-label="编辑节点文字"]:not(:disabled)');
  await until(() => evaluate(ui(field) + '?.value === ' + JSON.stringify(corrected[1])), 'read the native node text');
  await valueOf(field, edited[1]);
  await click('.form-popover form button[type=submit]');
  await waitForForm();
  await rendered(edited);
  assert.equal(await editedInsideFrame(), true);
  await shot('docx-55-smartart-edited-before-save');
  await saveDocument();
  await reopenSavedOffice(name, paper);
  await rendered(edited);
  assert.equal(await editedInsideFrame(), true);
  const renamed = unzipSync(readFileSync(source));
  for (const part of ['word/diagrams/data1.xml', cachePart]) {
    assert.match(Buffer.from(renamed[part]).toString(), /<a:t>Valve review<\/a:t>/u);
  }
  await shot('docx-55-smartart-edited-and-reopened');
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, 'docx-55-smartart-edited-and-reopened.docx'));
  await toggleMax(false);
  await resize(1280, 900);
}
