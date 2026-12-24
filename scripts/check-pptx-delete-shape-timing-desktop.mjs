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

const folder = 'regressions/timing-deletion';
const name = 'e518-delete-target-and-keep-independent-cues.pptx';
export const pptxDeleteShapeTimingFixtures = [folder + '/' + name];
const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const dialog = '.office-slideshow[open]';
const stage = dialog + ' .office-slideshow-stage[data-slide-id="256"]';
const draw = id => page + ' [data-slide-shape="' + id + '"]';
const shown = id => stage + ' [data-presentation-shape="' + id + '"]';
const btn = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';

export async function checkPptxDeleteShapeTimingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mediaFixture, mouseClick, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const expected = JSON.parse(readFileSync(join(mediaFixture,'__echoink_document_fixtures__/pptx',folder,'target-and-cue-fixture.json'),'utf8'));
  const file = join(project,name);
  const source = readFileSync(file);
  const read = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument() }))
    .content.presentation.slides.find(slide => slide.id === expected.slideId);
  const check = () => until(async () => {
    const slide = await read();
    return !slide.elements.some(shape => shape.id === expected.deletedShape) ? slide : undefined;
  }, 'the native deleted object leaves the active AST');
  const wait = (selector, message) => until(() => evaluate('Boolean(' + ui(selector) + ')'), message);
  const enterEdit = () => hit('open the native shape edit view', '.document-mode[aria-label="编辑"]');
  const connector = draw(expected.survivingConnector) + ' svg > path';
  const settledOpacity = async (selector, opacity) => {
    await wait(selector, 'render the actual animation node');
    await until(() => evaluate('getComputedStyle(' + ui(selector) + ')?.opacity === ' + JSON.stringify(opacity)),
      'paint opacity ' + opacity + ' at ' + selector);
  };
  const validate = slide => {
    assert.deepEqual(slide.animations.map(({id}) => id), expected.retainedTimingIds);
    const selected = slide.elements.find(shape => shape.id === expected.survivingConnector);
    assert.equal(selected.startConnection, undefined);
    assert.deepEqual(selected.endConnection, expected.survivingEndpoint);
    assert.equal(slide.elements.find(shape => shape.id === expected.duplicateImageShape).fill.partPath, expected.sharedResource);
    return { remaining:slide.animations.map(({id}) => id), geometry:selected.bounds };
  };
  const report = {};
  await resize(1536, 960);
  await call('Emulation.setEmulatedMedia', { features:[{ name:'prefers-reduced-motion', value:'no-preference' }] });
  await openOffice(name, page);
  await enterEdit();
  await hit('show drawing actions with the deletion target selected', tab('开始'));
  await wait(draw(expected.deletedShape), 'show authored Intake gate before deletion');
  await wait(connector, 'paint the original connected line');
  const path = await evaluate(ui(connector) + '.getAttribute("d")');
  assert.ok(path);
  const badge = id => draw(id) + ' svg pattern image';
  await until(() => evaluate(ui(badge(expected.duplicateImageShape)) + '?.getAttribute("href")?.startsWith("data:image/")'),
    'paint the native shared asset on the surviving badge before deletion');
  await shot('checklist-pptx-e518-timing-delete-source');
  assert.deepEqual((await read()).animations.map(({id}) => id), expected.originalAnimations.map(({id}) => id));
  await mouseClick(draw(expected.deletedShape));
  await hit('delete only the selected native Intake gate', btn('删除对象') + ':not(:disabled)');
  report.unsaved = validate(await check());
  const removed = async () => {
    await until(() => evaluate('!' + ui(draw(expected.deletedShape))), 'remove the old target from the actual editable canvas');
    const status=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    await until(() => evaluate(ui(page)+'.dataset.astRevision==='+JSON.stringify(String(status.astRevision))),
      'paint the actual committed AST revision after deletion');
    return {document:status.revision,ast:status.astRevision};
  };
  report.deleted = await removed();
  await hit('undo native deletion','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await wait(draw(expected.deletedShape),'restore the removed shape to the canvas');
  assert.deepEqual((await read()).animations.map(({id})=>id),expected.originalAnimations.map(({id})=>id));
  await hit('redo native deletion','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  validate(await check());
  report.redone = await removed();
  assert.deepEqual(readFileSync(file),source);
  assert.equal(await evaluate(ui(connector) + '?.getAttribute("d")'), path);
  await shot('checklist-pptx-e518-timing-delete-unsaved');

  await saveDocument();
  const bytes = readFileSync(file);
  const before = unzipSync(source), saved = unzipSync(bytes);
  assert.deepEqual(Object.keys(before).sort(), Object.keys(saved).sort());
  report.changedParts = Object.keys(saved).filter(part => !Buffer.from(saved[part]).equals(before[part]));
  assert.deepEqual(report.changedParts,[expected.shapePart]);
  await reopenSavedOffice(name, page);
  await enterEdit();
  report.reopened = validate(await check());
  assert.deepEqual(report.reopened,report.unsaved);
  await wait(connector, 'draw the detached endpoint beside the anchored surviving endpoint after cold reopen');
  assert.equal(await evaluate(ui(connector) + '.getAttribute("d")'), path);
  await until(() => evaluate(ui(badge(expected.duplicateImageShape)) + '?.getAttribute("href")?.startsWith("data:image/")'),
    'reload and paint the shared image asset on the unaffected badge');
  await hit('show saved animation entries after a cold reopen', tab('动画'));
  await hit('open the animation pane on the saved deck', btn('动画窗格'));
  const inPane = '.office-properties:not([hidden]) [data-slide-animation]';
  await until(async () => JSON.stringify(await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(inPane)
    + '), row => row.dataset.slideAnimation)')) === JSON.stringify(expected.retainedTimingIds), 'show only the two native surviving effects');
  await shot('checklist-pptx-e518-timing-delete-reopened');

  await hit('open the slideshow ribbon', tab('放映'));
  await mouseClick(btn('从当前页放映'));
  await wait(stage, 'paint the saved native drawing in the actual slide show');
  assert.equal(await evaluate('Boolean(' + ui(shown(expected.deletedShape)) + ')'), false);
  await settledOpacity(shown('5'),'1');
  await settledOpacity(shown('6'),'0');
  const firstParagraph = shown('7') + ' .slide-text-paragraph:first-child';
  await settledOpacity(firstParagraph,'0');
  await mouseClick(dialog + ' button[aria-label="下一页"]');
  report.fade = await until(() => evaluate(`(() => {
    const active = ${ui(shown('6'))}.getAnimations().map(animation => ({
      duration:animation.effect.getTiming().duration,
      keyframes:animation.effect.getKeyframes().map(frame => frame.opacity),
    }));
    return active.find(effect => effect.duration === 720);
  })()`), 'trigger the surviving real paint transition');
  assert.deepEqual(report.fade.keyframes,['0','1']);
  await settledOpacity(shown('6'),'1');
  await settledOpacity(firstParagraph,'0');
  await mouseClick(shown('6'));
  await settledOpacity(firstParagraph,'1');
  await settledOpacity(shown('5'),'1');
  await shot('checklist-pptx-e518-timing-delete-live-cue');
  await hit('close the verified native show', dialog + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    writeFileSync(join(savedChecklistSamples,name),bytes);
    writeFileSync(join(savedChecklistSamples,'e518-target-removal-desktop-proof.json'),JSON.stringify(report,null,2)+'\n');
  }
  passed('PPTX-E518','PPTX-C025');
  await toggleMax(false);
}
