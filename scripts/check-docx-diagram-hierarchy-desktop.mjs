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
import { unzipSync } from 'fflate';

export const diagramHierarchyFixtures = ['docx-94-canal-shift-smartart-hierarchy.docx'];

export async function checkDocxDiagramHierarchy(context) {
  await exerciseDiagramHierarchy(context);
  context.passed('DOCX-E191');
}

export async function exerciseDiagramHierarchy({ openOffice, reopenSavedOffice, saveDocument, activeDocument, host,
  evaluate, until, shot, hit, click, mouseClick, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, ui }) {
  const [name] = diagramHierarchyFixtures;
  const paper = '.document-body .office-page';
  const graphic = paper + ' .word-diagram[role="img"]';
  const editGraphic = graphic + '[data-word-diagram]';
  const ribbon = '.document-ribbon:not([hidden])';
  const diagram = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.word.blocks.find(item => item.drawingKind === 'diagram').diagram;
  const readPositions = () => evaluate('(() => { const diagram = ' + ui(graphic) + '; if (!diagram) return null;'
    + 'const box = diagram.getBoundingClientRect(); if (box.width < 200) return null;'
    + 'const labels = Object.fromEntries([...diagram.querySelectorAll(".word-diagram-label")].map(el => [el.textContent,'
    + 'el.getBoundingClientRect().top - box.top]));'
    + 'const lines = [...diagram.querySelectorAll("svg path[d]")].filter(line=>line.getTotalLength()>15 && line.getAttribute("stroke") !== "transparent").length;'
    + 'return { labels, lines }; })()');
  const node = (content, title) => content.hierarchy.find(item => item.title === title);
  const painted = (description, check) => until(async () => {
    const paint = await readPositions();
    return paint?.lines === 7 && Object.keys(paint.labels).length === 7 && check(paint.labels);
  }, description);
  const same = (a, b) => Math.abs(a - b) < 2;
  const promotePaint = labels => same(labels['Gauge log'], labels.Intake) &&
    same(labels['Gauge audit'], labels['Flow check']) && labels['Gauge audit'] > labels['Gauge log'] + 35;
  const demotePaint = labels => same(labels['Gauge log'], labels['Flow check']) &&
    labels['Gauge log'] > labels.Intake + 35 && labels['Gauge audit'] > labels['Gauge log'] + 35;
  const saved = readFileSync(join(project, name));
  const targets = ['word/diagrams/data1.xml', 'word/diagrams/drawing1.xml'];
  const artifacts = unzipSync(saved);
  const writeProof = (tag,previous) => {
    const bytes = readFileSync(join(project, name));
    const current = unzipSync(bytes);
    for (const part of targets) assert.notDeepEqual(current[part], previous[part]);
    for (const part of ['word/diagrams/layout1.xml', 'word/diagrams/quickStyle1.xml', 'word/diagrams/colors1.xml']) {
      assert.deepEqual(current[part], artifacts[part]);
    }
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      writeFileSync(join(savedChecklistSamples, tag + '-' + name), bytes);
    }
    return current;
  };
  async function edit() {
    await hit('Enter the native DOCX editor', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui(editGraphic) + ')'), 'Native SmartArt node has an editing selection surface');
    await evaluate(ui(editGraphic) + '.scrollIntoView({ block: "center" })');
    await mouseClick(editGraphic);
    await hit('Open SmartArt Design', ribbon + ' [role=tab][aria-label="SmartArt 设计"]');
  }
  async function change(label, id) {
    await hit(label, ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
    const picker = '.form-popover select[aria-label="节点"]';
    await until(() => evaluate(ui(picker) + '?.options.length > 0'), 'The diagram exposes the valid native node choices');
    await valueOf(picker, id);
    await click('.form-popover form button[type=submit]');
    await waitForForm();
  }

  await resize(1660, 1000);
  await openOffice(name, paper);
  await painted('The authored five-level native diagram shows real connectors and text', demotePaint);
  const initial = await diagram();
  const moving = node(initial, 'Gauge log');
  assert.equal(moving.parentId, node(initial, 'Intake').id);
  await shot('docx-94-original-hierarchy');
  await edit();
  await change('提升层级', moving.id);
  await painted('Promotion visibly moves the branch and its named child to the two higher rows', promotePaint);
  await saveDocument();
  const raisedParts=writeProof('promoted',artifacts);
  await reopenSavedOffice(name, paper);
  await painted('The higher levels and native connectors render after reopening the saved DOCX', promotePaint);
  const promoted = await diagram();
  assert.equal(node(promoted, 'Gauge log').parentId, node(initial, 'Shift lead').id);
  assert.equal(node(promoted, 'Gauge audit').parentId, moving.id);
  await shot('docx-94-promoted-hierarchy-reopened');

  await edit();
  await change('降低层级', moving.id);
  await painted('Demotion visibly moves only the selected branch into the intended preceding sibling', demotePaint);
  await saveDocument();
  // Returning to the original parent can restore the original semantic part byte-for-byte.
  const restored=writeProof('demoted',raisedParts);
  assert.deepEqual(restored[targets[0]],artifacts[targets[0]]);
  await reopenSavedOffice(name, paper);
  await painted('The original reporting structure renders again from the demoted native file', demotePaint);
  const demoted = await diagram();
  assert.deepEqual(demoted.hierarchy, initial.hierarchy);
  await shot('docx-94-demoted-hierarchy-reopened');
  await toggleMax(false);
  return {initial,promoted,demoted};
}
