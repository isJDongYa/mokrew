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
import { copyFileSync, mkdirSync } from 'node:fs';
import { basename, join } from 'node:path';

const fixture = 'regressions/modern-comments/pptx-52-optional-body-multi-monikers.pptx';
const name = basename(fixture);
const first = '.slide-surface[data-document-page="1"]';
const second = '.slide-surface[data-document-page="2"]';
const pane = '.office-properties:not([hidden])';
const canvas = '.document-body';
const drawingId = '{67D18DC0-BD0A-4EF5-9E89-41A2410AA183}';
const textId = '{67D18DC0-BD0A-4EF5-9E89-41A2410AA18A}';
const card = id => pane + ' [data-slide-comment=' + JSON.stringify('257:modern:' + id) + ']';
const link = (id, index) => card(id) + ' button[data-slide-comment-target=' + JSON.stringify(String(index)) + ']';

export const pptxCommentMonikersFixtures = [fixture];

export async function checkPptxCommentMonikersDesktop({
  openOffice, reopenSavedOffice, activeDocument, saveDocument, evaluate, until, hit, ui, shot, resize, toggleMax,
  host, project, savedChecklistSamples, passed,
}) {
  const view = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const show = async (selector, phrase) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(phrase) + ')'), phrase);
  const visible = async selector => until(() => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)'), 'visible ' + selector);
  const selectSlide = async (index) => {
    const select = 'select.slide-picker';
    await evaluate(ui(select) + '.value=' + JSON.stringify(String(index)) + ';' + ui(select) + '.dispatchEvent(new Event("change",{bubbles:true}))');
    await until(() => evaluate(ui(select) + '?.value === ' + JSON.stringify(String(index))), 'slide picker reached ' + index);
  };
  const editComments = async () => {
    await hit('edit the native multi-anchor document', '.document-mode[aria-label="编辑"]');
    await hit('open the Review ribbon', '.document-ribbon:not([hidden]) [role=tab][aria-label="审阅"]');
    if (!(await evaluate('Boolean(' + ui(card(drawingId)) + ')'))) {
      await hit('show the edit comments pane', '.document-ribbon:not([hidden]) button[aria-label="批注窗格"]');
    }
  };

  await resize(1500, 940);
  await openOffice(name, first);
  const reader = '.document-reading-controls:not([hidden]) ';
  const readerComments = reader + 'button[aria-label="批注窗格"]';
  const readerNotes = reader + 'button[aria-label="显示讲者备注"]';
  if (!(await evaluate(ui(readerComments) + '?.getAttribute("aria-pressed")==="true"'))) await hit('show comments', readerComments);
  if (!(await evaluate(ui(readerNotes) + '?.getAttribute("aria-pressed")==="true"'))) await hit('show notes', readerNotes);
  await selectSlide(2);
  const notes = '.office-notes:not([hidden]) textarea[aria-label="讲者备注"]';
  const noteText = await until(async () => {
    const current = (await view()).slides[1].notes.text;
    return current && await evaluate(ui(notes) + '?.value === ' + JSON.stringify(current)) ? current : undefined;
  }, 'speaker notes render independently on slide 2');
  await show(card(drawingId), 'Drawing target review');
  await show(card(drawingId) + ' .word-comment-reply', '无回复正文');
  await show(card(textId), 'Review three native text targets.');
  await show(second, 'Picture size and selection');
  await visible(notes);
  await visible(card(drawingId));
  assert.equal(await evaluate(ui(canvas) + '.contains(' + ui(notes) + ')'), false);
  assert.equal(await evaluate(ui(canvas) + '.contains(' + ui(card(drawingId)) + ')'), false);
  assert.equal(await evaluate(ui(second) + '.textContent.includes(' + JSON.stringify(noteText) + ')'), false);
  assert.equal(await evaluate(ui(second) + '.textContent.includes("Drawing target review")'), false);
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(card(drawingId) + ' [data-slide-comment-target]') + ').length'), 2);
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(card(textId) + ' [data-slide-comment-target]') + ').length'), 3);
  await hit('hide the comments pane independently', readerComments);
  await until(() => evaluate('!' + ui(card(drawingId)) + ' && Boolean(' + ui(notes) + ')'), 'hiding comments keeps the notes out and the slide visible');
  await hit('restore the comments pane independently', readerComments);
  await hit('hide the notes pane independently', readerNotes);
  await until(() => evaluate('!' + ui(notes) + ' && Boolean(' + ui(card(drawingId)) + ')'), 'hiding notes retains comments');
  await hit('restore the notes pane independently', readerNotes);
  await visible(notes);
  await shot('pptx-52-comment-monikers-distinct-reader-panes');

  await editComments();
  const target = id => second + ' [data-slide-shape=' + JSON.stringify(id) + '].office-active-object';
  const selectTarget = async (thread, index, shapeId) => {
    await hit('locate a specific native moniker', link(thread, index));
    await visible(target(shapeId));
  };
  await selectTarget(drawingId, 0, '2');
  await selectTarget(drawingId, 1, '5');
  await until(() => evaluate(ui(target('5') + ' img') + '?.naturalWidth > 0'), 'render the anchored native picture');
  await selectTarget(textId, 0, '2');
  const highlightText = () => evaluate('Array.from(CSS.highlights.get("office-slide-selection") || []).map(range=>range.toString()).join("")');
  await until(async () => (await highlightText()) === 'Picture', 'exact first text target on the canvas');
  await selectTarget(textId, 1, '3');
  await until(async () => (await highlightText()).includes('An independent copy'), 'whole-shape text target on the canvas');
  await evaluate(ui(card(textId)) + '.scrollIntoView({block:"nearest"})');
  await shot('pptx-52-comment-monikers-selected-second-text-anchor');
  await hit('navigate to the page of a text moniker without context', link(textId, 2));
  await until(() => evaluate('!' + ui(second + ' .office-active-object') + ' && !CSS.highlights.has("office-slide-selection")'),
    'a context-free text target clears the previous shape and text selection');
  await visible(second + ':not([hidden])');
  await shot('pptx-52-comment-monikers-context-free-page-anchor');

  const original = (await view()).slides[1].modernComments;
  await evaluate(ui(card(drawingId)) + '.scrollIntoView({block:"nearest"})');
  await hit('open the modern comment actions', card(drawingId) + ' button[aria-label="更多批注操作"]');
  await hit('resolve the bodyless modern thread', '.overlay-layer [role="menuitem"][aria-label="解决批注"]');
  await show(card(drawingId) + ' .word-comment-resolved', '已解决');
  await saveDocument();
  await reopenSavedOffice(name, first);
  await editComments();
  const reopened = (await view()).slides[1].modernComments;
  assert.deepEqual(reopened.map(thread => thread.anchor), original.map(thread => thread.anchor));
  assert.equal(Object.hasOwn(reopened[0], 'text'), false);
  assert.equal(Object.hasOwn(reopened[0].replies[0], 'text'), false);
  assert.equal(reopened[0].status, 'resolved');
  await selectTarget(drawingId, 1, '5');
  await until(() => evaluate(ui(target('5') + ' img') + '?.naturalWidth > 0'), 'paint the same resolved picture anchor after reopen');
  await evaluate(ui(card(drawingId)) + '.scrollIntoView({block:"nearest"})');
  await shot('pptx-52-comment-monikers-saved-reopened-picture-anchor');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-52-optional-body-multi-monikers-desktop-reopened.pptx'));
  }
  await toggleMax(false);
  passed('PPTX-R019');
  console.log('Verified the optional comment bodies and each available native drawing and text target after saving and reopening.');
}
