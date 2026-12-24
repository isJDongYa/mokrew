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

const fixture = 'pptx-40-master-colors-and-backgrounds.pptx';
const canvas = '.document-body .slide-surface[data-document-page="1"]';
const sorter = '.office-slide-sorter[open]';
const grid = sorter + ' .office-slide-sorter-grid';
const card = id => grid + ' [data-sorter-slide=' + JSON.stringify(id) + ']';
const ribbon = '.document-ribbon:not([hidden])';
const sectionGroup = id => grid + ' [data-sorter-section=' + JSON.stringify(id) + ']';
const select = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';
export const pptxSorterSectionFixtures = [fixture];

export async function checkPptxSorterSectionsDesktop(context) {
  const { activeDocument, call, evaluate, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, tree, until } = context;
  const file = join(project, fixture);
  const original = readFileSync(file);
  const press = async (name, code, number, modifiers = 0) => {
    const key = { key: name, code, windowsVirtualKeyCode: number, modifiers };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...key });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...key });
  };
  const click = async (selector, caption, modifiers = 0) => {
    await until(() => evaluate(select(selector) + '?.getClientRects().length'), caption);
    await evaluate(select(selector) + '.scrollIntoView({block:"nearest",inline:"nearest"})');
    if (!modifiers) await mouseClick(selector);
    else {
      const point = await mousePoint(selector);
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1, modifiers });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1, modifiers });
    }
  };
  const presentation = async () =>
    (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const openSorter = async () => {
    await click('.document-mode[aria-label="编辑"]', 'open the native slide editor');
    await click(ribbon + ' [role=tab][aria-label="视图"]', 'show the editing view ribbon');
    await click(ribbon + ' button[aria-label="幻灯片浏览"]', 'open the editable native slide grid');
    await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(grid + ' [role=option]') + ').length === 6'),
      'paint six native card slots');
  };
  const ids = suffix => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(grid + ' ' + suffix)}), node => node.dataset.sorterSlide)`);
  const selected = () => ids('[aria-selected="true"][data-sorter-slide]');
  const visible = () => ids('.office-slide-sorter-cards:not([hidden]) > [data-sorter-slide]');
  const header = id => sectionGroup(id) + ' > button';
  const state = id => evaluate(select(header(id)) + '?.getAttribute("aria-expanded")');
  const toggle = id => click(header(id), 'operate the slide section ' + id);
  const status = () => evaluate(select(sorter + ' [role=status]') + '.innerText');

  await resize(1560, 960);
  await openOffice(fixture, canvas);
  const originalDeck = await presentation();
  assert.deepEqual(originalDeck.sections.map(({ name, slideIds }) => [name, slideIds]), [
    ['Intake', ['256', '257']], ['Calibration', ['258', '259']], ['Review', ['260', '261']],
  ]);
  const [intake, calibration, review] = originalDeck.sections.map(section => section.id);
  await openSorter();
  for (const section of originalDeck.sections) {
    assert.equal(await state(section.id), 'true');
    assert.equal(await evaluate(select(header(section.id)) + '.innerText'), section.name);
    const members = await evaluate(`Array.from(${select(sectionGroup(section.id))}.querySelectorAll('[data-sorter-slide]'), node => node.dataset.sorterSlide)`);
    assert.deepEqual(members, section.slideIds);
    const controlled = await evaluate(`(() => {
      const title = ${select(header(section.id))};
      const cards = document.getElementById(title.getAttribute('aria-controls'));
      return cards?.parentElement === title.parentElement;
    })()`);
    assert.equal(controlled, true);
  }
  await until(() => evaluate(select(card('257') + ' .slide-surface .slide-shape') + '?.getClientRects().length'),
    'render a real authored slide thumbnail within its section');

  await click(card('257'), 'select the last Intake slide');
  await click(card('260'), 'append the first Review slide', 4);
  assert.deepEqual(await selected(), ['257', '260']);
  await toggle(intake);
  assert.equal(await state(intake), 'false');
  assert.equal(await evaluate(select(card('257')) + '.getClientRects().length'), 0);
  assert.deepEqual(await selected(), ['257', '260']);
  assert.deepEqual(await visible(), ['258', '259', '260', '261']);
  const collapsedSelectionStatus = await status();
  assert.equal(collapsedSelectionStatus, '已选择 2 页，其中 1 页已收起');

  await evaluate(select(card('258')) + '.focus()');
  await press('ArrowLeft', 'ArrowLeft', 37);
  assert.equal(await evaluate("document.activeElement.dataset.sorterSlide"), '258');
  await press('ArrowRight', 'ArrowRight', 39);
  assert.equal(await evaluate("document.activeElement.dataset.sorterSlide"), '259');
  await press('a', 'KeyA', 65, 4);
  assert.deepEqual(await selected(), ['257', '258', '259', '260', '261']);
  assert.equal(await evaluate(select(card('256')) + '.getAttribute("aria-selected")'), 'false');

  await toggle(intake);
  await toggle(calibration);
  assert.equal(await state(calibration), 'false');
  assert.deepEqual(await visible(), ['256', '257', '260', '261']);
  await click(card('257'), 'anchor a new visible range in Intake');
  await click(card('260'), 'extend the range across the collapsed Calibration section', 8);
  assert.deepEqual(await selected(), ['257', '260']);
  await click(card('257'), 'reset the range to Intake');
  await press('ArrowRight', 'ArrowRight', 39, 8);
  assert.equal(await evaluate("document.activeElement.dataset.sorterSlide"), '260');
  assert.deepEqual(await selected(), ['257', '260']);
  await toggle(intake);
  assert.deepEqual(await selected(), ['257', '260']);
  await shot('checklist-pptx-sorter-section-preserves-native-selection');

  await click(sorter + ' button[aria-label="隐藏所选"]:not(:disabled)', 'apply one native change to the two selected slide IDs');
  await until(() => evaluate(select(card('257')) + '?.dataset.hiddenSlide === "true" && '
    + select(card('260')) + '?.dataset.hiddenSlide === "true"'), 'show the refreshed native hidden properties');
  assert.deepEqual(await selected(), ['257', '260']);
  assert.deepEqual(await visible(), ['260', '261']);
  const hidden = (await presentation()).slides.filter(slide => slide.hidden).map(slide => slide.id);
  assert.deepEqual(hidden, ['257', '259', '260']);
  assert.deepEqual(readFileSync(file), original);
  assert.equal((await host.runtime.dispatch('document.status', { id: await activeDocument() })).dirty, true);
  await click(sorter + ' button[aria-label="关闭"]', 'return to the presentation editor');
  await saveDocument();

  const saved = readFileSync(file);
  const before = unzipSync(original), after = unzipSync(saved);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  const changedParts = Object.keys(after).filter(part => !Buffer.from(after[part]).equals(before[part])).sort();
  assert.deepEqual(changedParts, ['ppt/slides/slide2.xml', 'ppt/slides/slide5.xml']);
  for (const part of changedParts) assert.match(Buffer.from(after[part]).toString(), /<p:sld\b[^>]*show="0"/u);
  await reopenSavedOffice(fixture, canvas);
  const cold = await presentation();
  assert.deepEqual(cold.sections, originalDeck.sections);
  assert.deepEqual(cold.slides.filter(slide => slide.hidden).map(slide => slide.id), hidden);
  await openSorter();
  assert.equal(await state(intake), 'true');
  assert.equal(await state(calibration), 'true');
  assert.equal(await state(review), 'true');
  await toggle(calibration);
  assert.deepEqual(await visible(), ['256', '257', '260', '261']);
  const displayedHidden = await ids('.office-slide-sorter-cards:not([hidden]) > [data-hidden-slide=true]');
  assert.deepEqual(displayedHidden, ['257', '260']);
  await until(() => evaluate(select(card('260') + ' .slide-surface .slide-shape') + '?.getClientRects().length'),
    'render the saved Review card from the reopened native presentation');
  await shot('checklist-pptx-sorter-section-cold-reopen');
  await click(sorter + ' button[aria-label="关闭"]', 'close the reopened sorter');
  assert.deepEqual(readFileSync(file), saved);

  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  for (const bytes of [original, saved]) {
    const native = createPptxDocumentSession(file, bytes);
    try { assert.equal((await native.validateSchema({})).invalidParts, 0); }
    finally { native.close(); }
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-40-section-grid-reopened.pptx'), saved);
    writeFileSync(join(savedChecklistSamples, 'sorter-sections-proof.json'), JSON.stringify({
      sections: cold.sections, collapsedSelectionStatus, selectedForEdit: ['257', '260'], changedParts, hidden, displayedHidden,
    }, null, 2) + '\n');
  }
  passed('PPTX-R005');
  await toggleMax(false);
}
