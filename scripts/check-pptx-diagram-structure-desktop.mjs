import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-65-smartart-node-placement-and-levels.pptx';
export const pptxDiagramStructureFixtures = [name];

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
