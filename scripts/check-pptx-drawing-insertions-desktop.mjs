import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const fixtures = 'pptx-20-object-painters-and-drawing.pptx';
export const pptxDrawingInsertionFixtures = [fixtures];
const paper = number => `.document-body .slide-surface[data-document-page="${number}"]:not([hidden])`;
const button = caption => `button[aria-label=${JSON.stringify(caption)}]`;

export async function checkPptxDrawingInsertionsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, pressEnter, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf } = context;
  const path = join(project, fixtures);
  const original = unzipSync(readFileSync(path));
  const view = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const body = id => `${paper(2)} [data-slide-shape="${id}"]`;
  const coldShape = id => `${paper(2)} [data-slide-text-object="slide:${id}"]`;
  const connectorPath = ' svg.office-slide-connector > path[d]';
  const drag = async (startX, startY, endX, endY) => {
    const rect = await evaluate(`${ui(paper(2))}.getBoundingClientRect().toJSON()`);
    const start = { x: rect.left + rect.width * startX, y: rect.top + rect.height * startY };
    const end = { x: rect.left + rect.width * endX, y: rect.top + rect.height * endY };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
  };

  await resize(1740, 1050);
  await openOffice(fixtures, paper(1));
  await hit('enter the editable drawing canvas', button('编辑') + '.document-mode');
  await hit('choose the second slide', '.office-nav [data-slide-number="2"]');
  await until(() => evaluate(`Boolean(${ui(paper(2))})`), 'display the second slide');
  const authored = new Set((await view()).slides[1].elements.map(shape => shape.id));
  const inserted = async predicate => (await view()).slides[1].elements.find(shape => !authored.has(shape.id) && predicate(shape));
  await hit('show the insert ribbon', '[role=tab][aria-label="插入"]');
  await hit('draw a text box', '.document-ribbon ' + button('文本框'));
  await drag(.10, .68, .38, .77);
  const input = paper(2) + ' .office-active-object textarea.document-inline-input';
  await until(() => evaluate(`document.activeElement === ${ui(input)}`), 'put the caret in the new native box');
  const wording = 'Confirm the dispatch seal';
  await pressEnter(input, wording);
  const text = await until(async () => {
    const shape = await inserted(item => item.textBox && item.text === wording);
    return shape && await evaluate(`${ui(body(shape.id))}?.textContent === ${JSON.stringify(wording)}`) && shape;
  }, 'display the text typed into the new native box');

  await hit('open insertable preset shapes', '.document-ribbon ' + button('形状'));
  await hit('pick an ellipse preset', '[role=menuitem][aria-label="椭圆"]');
  await drag(.09, .31, .26, .47);
  const ellipse = await until(async () => {
    const shape = await inserted(item => item.geometry?.preset === 'ellipse');
    return shape && await evaluate(`Boolean(${ui(body(shape.id) + '[data-shape-preset="ellipse"]')})`) && shape;
  }, 'display the newly drawn editable ellipse');

  await hit('draw a connector', '.document-ribbon ' + button('连接线'));
  await drag(.76, .68, .49, .83);
  const connector = await until(async () => {
    const shape = await inserted(item => item.type === 'connector');
    return shape && await evaluate(`Boolean(${ui(body(shape.id) + connectorPath)})`) && shape;
  }, 'display the newly drawn connector');
  assert.deepEqual([connector.flipHorizontal, connector.flipVertical], [true, false]);
  const deck = await view();
  const size = deck.slideSize;
  assert.ok(Math.abs(text.bounds.width / size.width - .28) < .003);
  assert.ok(Math.abs(ellipse.bounds.width / size.width - .17) < .003);
  assert.ok(Math.abs(connector.bounds.width / size.width - .27) < .003);
  await saveDocument();

  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(saved).filter(part => Buffer.compare(saved[part], original[part]) !== 0), [deck.slides[1].partPath]);
  await reopenSavedOffice(fixtures, paper(1));
  await hit('show the whole saved slide', '.document-reading-controls ' + button('单页查看'));
  await valueOf('select.slide-picker', '2');
  await until(() => evaluate(`Boolean(${ui(coldShape(text.id))}?.textContent.includes(${JSON.stringify(wording)}) &&
    ${ui(coldShape(ellipse.id) + ' svg[data-geometry="ellipse"] > path[d]')} && ${ui(coldShape(connector.id) + connectorPath)})`),
  'draw the three persisted native shapes after reopening');
  for (const shape of [text, ellipse, connector]) {
    const reopened = await inserted(item => item.id === shape.id);
    assert.deepEqual(reopened.bounds, shape.bounds);
  }
  await shot('pptx-20-native-drawings-cold-reopened');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'pptx-20-desktop-drawing-insertions.pptx'));
  passed('PPTX-E125', 'PPTX-E168', 'PPTX-E174');
  await toggleMax(false);
  await resize(1280, 900);
}
