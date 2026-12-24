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
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'regressions/slide-layouts/pptx-75-inherited-title-layout-switch.pptx';
const name = basename(fixture);
const layout6 = 'ppt/slideLayouts/slideLayout6.xml';
const layout14 = 'ppt/slideLayouts/slideLayout14.xml';
const page = index => '.office-center > .document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const title = index => page(index) + ' [data-slide-text-object="slide:2"]';
const ribbon = '.document-ribbon:not([hidden]) ';
const form = '.form-popover';
const selectLayout = ribbon + 'button[aria-label="版式"]';
const shapeText = 'Keep this locally edited title across layout changes.';
const inherited = { x: 1320000, y: 490000, width: 6500000, height: 820000 };
const pageSize = { width: 12191695, height: 6858000 };

export const pptxLayoutAstFixtures = [fixture];

export async function checkPptxLayoutAstDesktop(context) {
  const { openOffice, reopenSavedOffice, activeDocument, saveDocument, evaluate, until, hit, valueOf, ui, shot,
    resize, toggleMax, host, project, savedChecklistSamples, passed, waitForForm, call } = context;
  const chooseLayout = async part => {
    await hit('open the layout gallery', selectLayout);
    await hit('choose the layout by native part', '.office-slide-layout-option[data-layout-part=' + JSON.stringify(part) + ']');
  };
  let authored;
  const state = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const readTitle = (presentation, index) => presentation.slides[index - 1].elements.find(shape => shape.id === '2');
  const fontFamily = index => evaluate('getComputedStyle(' + ui(title(index) + ' .slide-text-paragraph span') + ').fontFamily');
  const testPaint = (index, color) => until(() => evaluate('getComputedStyle(' + ui(page(index)) + ').backgroundColor === ' + JSON.stringify(color)), 'paint selected layout background');
  const current = async (index, part) => {
    const bookmark = '.office-nav [data-slide-number=' + JSON.stringify(String(index)) + ']';
    await hit('select slide ' + index, bookmark);
    await until(() => evaluate(ui(bookmark) + '?.getAttribute("aria-current") === "page" && '
      + ui(selectLayout) + '?.dataset.layoutPart === ' + JSON.stringify(part)), 'select requested slide and existing layout');
  };
  const checkBounds = async (index, wanted) => {
    const offsets = await evaluate(`(() => {
      const p = ${ui(page(index))}.getBoundingClientRect();
      const t = ${ui(title(index))}.getBoundingClientRect();
      return [(t.x-p.x)/p.width,(t.y-p.y)/p.height,t.width/p.width,t.height/p.height];
    })()`);
    const expected = [wanted.x/pageSize.width,wanted.y/pageSize.height,wanted.width/pageSize.width,wanted.height/pageSize.height];
    assert.ok(offsets.every((value,index) => Math.abs(value - expected[index]) < .002),
      'authored versus inherited canvas geometry: ' + JSON.stringify({ offsets, expected }));
  };
  const withFirst = async (sample, name = shapeText) => {
    const slide = sample.slides[0], target = readTitle(sample, 1);
    assert.equal(slide.layout.partPath, layout14);
    assert.equal(slide.master.name, 'Ferry telemetry master');
    assert.equal(target.text, name);
    assert.equal(target.placeholderSources.layout.partPath, layout14);
    assert.equal(target.placeholderSources.master.partPath, 'ppt/slideMasters/slideMaster3.xml');
    assert.equal(target.placeholderSources.transform, 'layout');
    assert.deepEqual(target.bounds, inherited);
    assert.equal(target.textBody.paragraphs[0].defaultRunProperties.fontFamily, 'Menlo');
    assert.equal(target.textBody.paragraphs[0].defaultRunProperties.fontSize, 25);
  };
  const withSecond = (sample) => {
    const slide = sample.slides[1], target = readTitle(sample, 2);
    assert.equal(slide.layout.partPath, layout6);
    assert.equal(slide.master.name, 'Dispatch master');
    assert.equal(target.placeholderSources.transform, 'direct');
    assert.equal(target.placeholderSources.layout.partPath, layout6);
    assert.deepEqual(target.bounds, authored);
  };

  await resize(1600, 975);
  await openOffice(name, page(1));
  const diskBefore = readFileSync(join(project, name));
  const starting = await state();
  const stableShape = readTitle(starting, 1).meta.nodeId;
  assert.equal(starting.slides[0].layout.partPath, layout6);
  assert.match(await fontFamily(1), /Georgia/u);
  await hit('enable presentation editing', '.document-mode[aria-label="编辑"]');
  await hit('open the Home ribbon', ribbon + '[role=tab][aria-label="开始"]');
  await current(1, layout6);
  await hit('edit the first title through the native text replacement UI', ribbon + 'button[aria-label="替换文字"]');
  await until(() => evaluate('Boolean(' + ui(form + ' input') + ')'), 'open the PPTX replacement dialog');
  await evaluate(`(() => {
    const form = ${ui(form)};
    const [from,to] = form.querySelectorAll('input');
    from.value='Layout color mapping';
    to.value=${JSON.stringify(shapeText)};
    from.form.requestSubmit();
  })()`);
  await waitForForm();
  await until(() => evaluate(ui(title(1)) + '?.textContent.includes(' + JSON.stringify(shapeText) + ')'), 'show locally edited text in the inherited placeholder');
  await chooseLayout(layout14);
  await until(async () => (await state()).slides[0].master.name === 'Ferry telemetry master', 'update the current AST master from the Home layout selector');
  await withFirst(await state());
  assert.equal(readTitle(await state(), 1).meta.nodeId, stableShape);
  await testPaint(1, 'rgb(248, 238, 197)');
  await checkBounds(1, inherited);
  await until(async () => /Menlo/u.test(await fontFamily(1)), 'render the new inherited font');
  await shot('pptx-75-before-save-current-layout-placeholder');

  await current(2, layout14);
  const fresh = await state();
  const oldBounds = readTitle(fresh, 2).bounds;
  const from = await evaluate(`(() => {
    const target = ${ui(title(2))};
    const b = target.getBoundingClientRect();
    const x = b.x + b.width * .45, y = b.y + b.height * .55;
    if (!target.contains(document.elementFromPoint(x, y))) throw new Error('The local title is obscured');
    return { x, y };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: from.x - 32, y: from.y - 21, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: from.x - 54, y: from.y - 29, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: from.x - 54, y: from.y - 29, button: 'left', clickCount: 1 });
  authored = await until(async () => {
    const bounds = readTitle(await state(), 2).bounds;
    return bounds.x !== oldBounds.x && bounds.y !== oldBounds.y ? bounds : undefined;
  }, 'commit the real canvas drag as an unsaved local transform');
  const changed = await host.runtime.dispatch('document.status', { id: await activeDocument() });
  await until(() => evaluate(ui(page(2)) + '?.dataset.documentRevision === ' + JSON.stringify(String(changed.revision))),
    'present the post-drag revision before opening the layout gallery');
  await hit('show the Home layout control again', ribbon + '[role=tab][aria-label="开始"]');
  await until(() => evaluate(ui(selectLayout) + '?.dataset.layoutPart === ' + JSON.stringify(layout14)), 'render the layout control for the edited second slide');
  await chooseLayout(layout6);
  await until(async () => (await state()).slides[1].layout.partPath === layout6, 'switch the second slide to the other layout');
  withSecond(await state());
  await testPaint(2, 'rgb(203, 233, 242)');
  await checkBounds(2, authored);
  assert.deepEqual(readFileSync(join(project, name)), diskBefore);
  await shot('pptx-75-before-save-preserved-local-transform');

  await saveDocument();
  await reopenSavedOffice(name, page(1));
  await withFirst(await state());
  withSecond(await state());
  await hit('show one complete slide after reopening', '.document-reading-controls button[aria-label="单页查看"]');
  const visibleTitle = index => until(() => evaluate(`(() => {
    const shape = ${ui(title(index))};
    if (!shape) return false;
    const box = shape.getBoundingClientRect();
    const view = shape.closest('.document-body').getBoundingClientRect();
    return box.top >= view.top && box.bottom <= view.bottom;
  })()`), 'display the complete cold-reopened title on slide ' + index);
  await valueOf('select.slide-picker', '1');
  await visibleTitle(1);
  await testPaint(1, 'rgb(248, 238, 197)');
  await checkBounds(1, inherited);
  await until(async () => /Menlo/u.test(await fontFamily(1)), 'render the new inherited font after cold reopen');
  await shot('pptx-75-cold-reopened-inherited-layout');
  await valueOf('select.slide-picker', '2');
  await visibleTitle(2);
  await testPaint(2, 'rgb(203, 233, 242)');
  await checkBounds(2, authored);
  await shot('pptx-75-cold-reopened-local-transform');

  const before = unzipSync(diskBefore);
  const after = unzipSync(readFileSync(join(project, name)));
  const changes = Object.keys(before).filter(part => !Buffer.from(before[part]).equals(after[part])).sort();
  assert.deepEqual(changes, ['ppt/slides/_rels/slide1.xml.rels','ppt/slides/_rels/slide2.xml.rels','ppt/slides/slide1.xml','ppt/slides/slide2.xml']);
  assert.match(Buffer.from(after['ppt/slides/_rels/slide1.xml.rels']).toString(), /Target="\.\.\/slideLayouts\/slideLayout14\.xml"/u);
  assert.match(Buffer.from(after['ppt/slides/_rels/slide2.xml.rels']).toString(), /Target="\.\.\/slideLayouts\/slideLayout6\.xml"/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-75-ui-layout-ast-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-75-layout-native-relations.json'), JSON.stringify({
      changes, firstLayout: layout14, secondLayout: layout6, inheritedBounds: inherited, authoredBounds: authored, inheritedFont: 'Menlo',
    }, null, 2));
  }
  await toggleMax(false);
  passed('PPTX-E073','PPTX-E517');
}
