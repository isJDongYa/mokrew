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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { commitSlideText, selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';

const drawingFile = 'pptx-18-canvas-geometry-and-groups.pptx';
const tableFile = 'pptx-13-native-text-replacement.pptx';
const page = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const drawing = page(1) + ' [data-slide-shape="4"]';
const editDrawing = drawing + ' ' + slideTextEditor;
const neighbor = page(1) + ' [data-slide-shape="5"]';
const editNeighbor = neighbor + ' ' + slideTextEditor;
const cell = page(3) + ' [data-slide-cell="3:cell:1:1"]';
const editCell = cell + slideTextEditor;
const draftButton = '.slide-draft-status:not([hidden])';
const mode = '.document-mode';
const save = '.office-quick-actions button[aria-label="保存"]';
const closeDialog = '.editor-close-dialog[open]';
const tabTitle = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
const area = '.document-ribbon [role=tab][data-office-tab="shape"]';
const angle = '.form-popover input[aria-label="角度"]';
const quote = JSON.stringify;

export const pptxEditRecoveryFixtures = [drawingFile, tableFile];

export async function checkPptxEditRecoveryDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const status = async id => host.runtime.dispatch('document.status', { id: id ?? await activeDocument() });
  const model = async id => (await host.runtime.dispatch('document.preview', { id, view: 'workbench' })).content.presentation;
  const shape = async id => (await model(id)).slides[0].elements.find(shape => shape.id === '4');
  const adjacent = async id => (await model(id)).slides[0].elements.find(shape => shape.id === '5');
  const table = async id => (await model(id)).slides[2].elements.find(shape => shape.id === '3').rows[1].cells[1];
  const visible = selector => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)');
  const wait = (selector, detail) => until(() => visible(selector), detail);
  const edit = async () => {
    if (await visible(mode + '[aria-label="编辑"]')) await hit('edit the native document', mode + '[aria-label="编辑"]');
    await wait(mode + '[aria-label="只读"]:not([aria-busy])', 'settle the active editor mode');
  };
  const ready = async (index, selector) => {
    const revision = (await status()).revision;
    try {
      await until(() => evaluate(ui(page(index)) + '?.dataset.documentRevision === ' + quote(String(revision))
        + ' && Boolean(' + ui(selector) + ')'), 'draw the latest slide contents');
    } catch (cause) {
      const current=await status();
      const uiState=await evaluate(`({page:document.querySelector('.document-body .slide-surface:not([hidden])')?.dataset,
        target:!!${ui(selector)},root:document.querySelector('.document-body')?.dataset,
        active:document.activeElement?.className,editor:!!document.querySelector('[data-slide-inline-editor]'),
        notice:document.querySelector('#notice')?.textContent})`);
      throw new Error(JSON.stringify({revision,index,current:current.revision,uiState}),{cause});
    }
  };
  const key = async (name, windowsVirtualKeyCode, modifiers = 0) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: name, code: name, windowsVirtualKeyCode, modifiers });
  };
  const focusText = async (owner, editor) => {
    await evaluate(ui(owner) + '.focus({preventScroll:true})');
    await key('F2', 113);
    await until(() => evaluate('document.activeElement === ' + ui(editor)), 'focus the native canvas text editor');
  };
  const select = (editor, start) => evaluate(selectSlideText(ui(editor), start));
  const input = text => call('Input.insertText', { text });
  const history = label => hit(label, '.office-quick-actions button[aria-label=' + quote(label) + ']:not(:disabled)');
  const activate = name => hit('activate the existing native tab ' + name, tabTitle(name));
  const inject = (id, kind, behavior) => evaluate(`(() => {
    const fetch = window.fetch;
    const probe = window.pptxEditProbe = { commands: [], saves: 0, held: false, restore() { window.fetch = fetch } };
    window.fetch = async (url, init) => {
      const payload = url === '/api/action' && typeof init?.body === 'string' && JSON.parse(init.body);
      if (payload?.args?.id !== ${quote(id)}) return fetch(url, init);
      if (payload.action === 'document.save') probe.saves++;
      if (payload.action !== 'document.command' || payload.args.command?.kind !== ${quote(kind)}) return fetch(url, init);
      probe.commands.push(payload.args);
      if (probe.commands.length !== 1) return fetch(url, init);
      if (${quote(behavior)} === 'reject') return new Response(JSON.stringify({ error: 'Controlled native write failure' }),
        { status: 503, headers: { 'Content-Type': 'application/json' } });
      const response = await fetch(url, init);
      probe.held = true;
      return new Promise(resolve => { probe.release = () => resolve(response) });
    };
  })()`);
  const removeProbe = () => evaluate('window.pptxEditProbe?.release?.(); window.pptxEditProbe?.restore(); delete window.pptxEditProbe');
  const probe = () => evaluate('({saves:window.pptxEditProbe.saves, commands:window.pptxEditProbe.commands})');
  const choose = label => hit(label, '.menu [role=menuitem][aria-label=' + quote(label) + ']');

  await resize(1660, 980);
  await openOffice(drawingFile, page(1));
  await edit();
  await ready(1, drawing);
  const id = await activeDocument();
  const initial = await status(id);
  const original = await shape(id);
  const originalFile = readFileSync(join(project, drawingFile));
  const insertAt = 'Intake'.length;
  const first = original.text.slice(0, insertAt) + '✓' + original.text.slice(insertAt);
  const edited = original.text.slice(0, insertAt) + '✓α' + original.text.slice(insertAt);
  await focusText(drawing, editDrawing);
  await select(editDrawing, insertAt);
  for (const character of ['a', 'b', 'c']) await input(character);
  const typedGroup = original.text.slice(0, insertAt) + 'abc' + original.text.slice(insertAt);
  assert.equal(await evaluate(ui(editDrawing) + '.textContent'), typedGroup);
  const shortcut = process.platform === 'darwin' ? 4 : 2;
  await key('z', 90, shortcut);
  assert.equal(await evaluate(ui(editDrawing) + '.textContent'), original.text);
  await key('z', 90, shortcut | 8);
  assert.equal(await evaluate(ui(editDrawing) + '.textContent'), typedGroup);
  await key('z', 90, shortcut);
  assert.equal((await status(id)).cursor, initial.cursor);
  await input('✓');
  await inject(id, 'presentation.setShapeTextCharacters', 'reject');
  let rejected;
  try {
    await evaluate(ui(save) + '.click()');
    await wait(draftButton, 'retain the rejected canvas input and expose the recovery control');
    await until(() => evaluate(ui('#notice') + '?.textContent.includes("Controlled native write failure")'), 'show the rejected native write');
    rejected = await probe();
    assert.equal(rejected.saves, 0);
    assert.equal(rejected.commands.length, 1);
    assert.equal(rejected.commands[0].revision, initial.revision);
    assert.equal(rejected.commands[0].command.shapeId, '4');
    assert.equal((await status(id)).cursor, initial.cursor);
    assert.equal((await shape(id)).text, original.text);
    assert.deepEqual(readFileSync(join(project, drawingFile)), originalFile);
    await wait(drawing + '.office-active-object', 'keep the original drawing selected after the failure');
    await shot('pptx-ui-029-rejected-text-retained');
  } finally { await removeProbe() }

  await toggleMax(false);
  await hit('try closing the presentation that has a retained draft', tabTitle(drawingFile) + ' ~ .tab-close');
  await wait(closeDialog + ' button[aria-label="保存并关闭"]:disabled', 'explain that the rejected text needs recovery before saving');
  await hit('cancel closing and keep the rejected text', closeDialog + ' button[aria-label="取消"]');
  await wait(draftButton, 'leave the failed input available after canceling close');
  await openOffice(tableFile, page(1));
  const tableId = await activeDocument();
  assert.notEqual(tableId, id);
  assert.equal(await visible(draftButton), false);
  await toggleMax(false);
  await activate(drawingFile);
  await toggleMax(true);
  await ready(1, drawing);
  await hit('open the recovered drafts for the original presentation', draftButton);
  await hit('open the recovery options for the original drawing', '.menu [role=menuitem][aria-haspopup="menu"]');
  await choose('继续编辑');
  await until(() => evaluate('document.activeElement === ' + ui(editDrawing) + ' && ' + ui(editDrawing) + '.textContent === ' + quote(first)),
    'open the failed input back in the original drawing');
  await input('α');
  assert.equal(await evaluate(ui(editDrawing) + '.textContent'), edited);
  await inject(id, 'presentation.setShapeTextCharacters', 'hold');
  let waitingSave;
  try {
    await evaluate(ui(save) + '.click()');
    await until(() => evaluate('window.pptxEditProbe.held'), 'hold the actual accepted text command response');
    waitingSave = await probe();
    assert.equal(waitingSave.saves, 0);
    assert.equal((await shape(id)).text, edited);
    assert.deepEqual(readFileSync(join(project, drawingFile)), originalFile);
    await evaluate('window.pptxEditProbe.release()');
    await until(async () => !(await status(id)).dirty && (await probe()).saves === 1, 'save once the pending canvas text is confirmed');
    await until(async () => !await visible(draftButton), 'clear the recovered draft after the native write succeeds');
  } finally { await removeProbe() }
  await history('撤销');
  await until(async () => (await shape(id)).text === original.text, 'undo the recovered input as one native transaction');
  await history('重做');
  await until(async () => (await shape(id)).text === edited, 'redo the recovered input as one native transaction');
  await ready(1, drawing);

  const openAngle = async () => {
    await hit('select the shape for the numeric property', drawing);
    await hit('show the object formatting tab', area);
    await hit('open the numeric rotation form', '.document-ribbon button[aria-label="旋转"]');
    await wait(angle, 'focus the rotation value field');
  };
  const submitAngle = value => evaluate(ui(angle) + '.value = ' + quote(value) + '; ' + ui('.form-popover form') + '.requestSubmit()');
  await openAngle();
  await inject(id, 'presentation.setShapeTransform', 'reject');
  let rejectedAngle;
  try {
    await submitAngle('26.5');
    await until(() => evaluate(ui(angle) + '?.value === "26.5" && !' + ui('.form-popover button[type=submit]') + '?.disabled'
      + ' && window.pptxEditProbe.commands.length === 1'), 'retain the numeric input and enable retry after rejection');
    rejectedAngle = await probe();
    assert.equal((await shape(id)).rotation, original.rotation);
    await shot('pptx-ui-029-rejected-number-retained');
    await key('Escape', 27);
    await until(async () => !await visible(angle), 'cancel the rejected numeric command');
    await wait(drawing + '.office-active-object', 'restore the selected native object after cancel');
  } finally { await removeProbe() }

  await openAngle();
  await inject(id, 'presentation.setShapeTransform', 'hold');
  let delayed;
  try {
    await submitAngle('31.25');
    await until(() => evaluate('window.pptxEditProbe.held'), 'hold the real response to the original native numeric command');
    assert.equal((await shape(id)).rotation, 31.25);
    await toggleMax(false);
    await activate(tableFile);
    await edit();
    const alternateBefore = await status(tableId);
    await hit('open the styled native cell on the other presentation', '.office-nav [data-slide-number="3"]');
    await ready(3, cell);
    await focusText(cell, editCell);
    const otherText = await evaluate(ui(editCell) + '.textContent');
    await input('β');
    delayed = await probe();
    await evaluate('window.pptxEditProbe.release()');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    assert.equal(await activeDocument(), tableId);
    assert.equal(await evaluate('document.activeElement === ' + ui(editCell)), true);
    assert.equal(await evaluate(ui(editCell) + '.textContent'), otherText + 'β');
    assert.equal((await status(tableId)).revision, alternateBefore.revision);
    await shot('pptx-ui-029-late-command-other-document');
    await key('Escape', 27);
  } finally { await removeProbe() }

  await focusText(cell, editCell);
  const originalCell = (await table(tableId)).text;
  const originalTableFile = readFileSync(join(project, tableFile));
  const closeActiveTable = async () => {
    await evaluate(ui(tabTitle(tableFile) + ' ~ .tab-close') + '.click()');
    await wait(closeDialog, 'finish the live cell input before offering dirty close choices');
  };
  await input('δ');
  await closeActiveTable();
  assert.equal((await table(tableId)).text, originalCell + 'δ');
  await hit('continue editing the dirty presentation', closeDialog + ' button[aria-label="取消"]');
  assert.equal((await status(tableId)).dirty, true);
  await closeActiveTable();
  await hit('discard the first unsaved close attempt', closeDialog + ' button[aria-label="放弃"]');
  await until(async () => !await visible(tabTitle(tableFile)), 'close and discard the first cell edit');
  assert.deepEqual(readFileSync(join(project, tableFile)), originalTableFile);
  // Reopening restores the last viewed page. Navigate explicitly below.
  await openOffice(tableFile, '.slide-surface:not([hidden])');
  await edit();
  const reopenedTableId = await activeDocument();
  await hit('return to the native table slide', '.office-nav [data-slide-number="3"]');
  await ready(3, cell);
  assert.equal((await table(reopenedTableId)).text, originalCell);
  await toggleMax(false);
  await focusText(cell, editCell);
  await input('ω');
  await closeActiveTable();
  await hit('save and close with the final cell input', closeDialog + ' button[aria-label="保存并关闭"]');
  await until(async () => !await visible(tabTitle(tableFile)), 'close only after persisting the last cell input');
  const tableBytes = readFileSync(join(project, tableFile));
  assert.notDeepEqual(tableBytes, originalTableFile);
  await openOffice(tableFile, '.slide-surface:not([hidden])');
  const finalTableId = await activeDocument();
  assert.equal((await table(finalTableId)).text, originalCell + 'ω');
  await toggleMax(false);
  await activate(drawingFile);
  await toggleMax(true);
  await ready(1, drawing);
  await history('撤销');
  await until(async () => (await shape(id)).rotation === original.rotation, 'undo the late response on its owning document');
  await history('重做');
  await until(async () => (await shape(id)).rotation === 31.25, 'redo the numeric edit on its owning document');
  await ready(1, drawing);
  const neighborBefore = (await adjacent(id)).text;
  const finalAngle = 39.5;
  await openAngle();
  await inject(id, 'presentation.setShapeTransform', 'hold');
  let sameDocument;
  try {
    await submitAngle(String(finalAngle));
    await until(() => evaluate('window.pptxEditProbe.held'), 'hold a different native command before entering another object in the same document');
    const changed = await status(id);
    assert.equal((await shape(id)).rotation, finalAngle);
    await key('Escape', 27);
    await until(async () => !await visible(angle), 'leave the pending property form before editing the neighboring object');
    await focusText(neighbor, editNeighbor);
    await input('ζ');
    const oldPaint = await evaluate(ui(page(1)) + '.dataset.documentRevision');
    await evaluate('window.pptxEditProbe.release()');
    const hostRevision = '.document-body[data-current-document-revision=' + quote(String(changed.revision)) + ']';
    await wait(hostRevision, 'observe the accepted revision while the other editor remains attached');
    assert.equal(await evaluate('document.activeElement === ' + ui(editNeighbor)), true);
    assert.equal(await evaluate(ui(editNeighbor) + '.textContent'), neighborBefore + 'ζ');
    assert.equal(await evaluate(ui(page(1)) + '.dataset.documentRevision'), oldPaint);
    await shot('pptx-ui-029-late-command-same-document');
    await commitSlideText(context);
    await until(async () => (await adjacent(id)).text === neighborBefore + 'ζ', 'submit the intact text against the newly accepted model');
    assert.equal((await status(id)).revision, changed.revision + 1);
    sameDocument = { oldPaint, accepted: changed.revision, newText: neighborBefore + 'ζ', angle: finalAngle };
  } finally { await removeProbe() }
  await ready(1, neighbor);
  await history('撤销');
  await until(async () => (await adjacent(id)).text === neighborBefore, 'undo only the new text next to the late geometry change');
  assert.equal((await shape(id)).rotation, finalAngle);
  await history('重做');
  await until(async () => (await adjacent(id)).text === neighborBefore + 'ζ', 'redo the adjacent text at the correct revision');
  await saveDocument();
  await reopenSavedOffice(drawingFile, page(1));
  const coldId = await activeDocument();
  const cold = await shape(coldId);
  assert.equal(cold.text, edited);
  assert.equal(cold.rotation, finalAngle);
  assert.equal((await adjacent(coldId)).text, neighborBefore + 'ζ');
  const savedParts = unzipSync(readFileSync(join(project, drawingFile)));
  const originalParts = unzipSync(originalFile);
  const coldSlide = (await model(coldId)).slides[0];
  for (const part of [coldSlide.layout.partPath, coldSlide.master.partPath]) assert.deepEqual(savedParts[part], originalParts[part]);
  await edit();
  await hit('choose native slideshow', '.document-ribbon [role=tab][aria-label="放映"]');
  await hit('run the saved slide from the beginning', '.document-ribbon button[aria-label="从头放映"]');
  const stage = '.office-slideshow[open] .office-slideshow-viewport [data-presentation-shape="4"]';
  await until(() => evaluate(ui(stage) + '?.textContent.includes(' + quote(edited) + ')'), 'paint the saved recovery on the actual stage');
  const stageAngle = await evaluate(`(() => {
    const transform = new DOMMatrix(getComputedStyle(${ui(stage)}).transform);
    return Math.atan2(transform.b, transform.a) * 180 / Math.PI;
  })()`);
  assert.ok(Math.abs(stageAngle - finalAngle) < .001, String(stageAngle));
  await shot('pptx-ui-029-recovered-text-and-angle-on-stage');
  await hit('exit the real slideshow', '.office-slideshow[open] button[aria-label="关闭"]');

  await hit('open the Home controls for an intervening native text change', '.document-ribbon [role=tab][aria-label="开始"]');
  await hit('open the native text replacement form', '.document-ribbon button[aria-label="替换文字"]');
  const newSource = 'Published adjacent copy';
  await inject(coldId, 'presentation.replaceText', 'hold');
  let staleSource;
  try {
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const [from, to] = form.querySelectorAll('input');
      from.value = ${quote(neighborBefore + 'ζ')};
      to.value = ${quote(newSource)};
      form.requestSubmit();
    })()`);
    await until(() => evaluate('window.pptxEditProbe.held'), 'hold an accepted change to the same text the editor is about to open');
    const changed = await status(coldId);
    assert.equal((await adjacent(coldId)).text, newSource);
    await key('Escape', 27);
    await until(async () => !await visible('.form-popover'), 'return to the canvas while the native replacement is in transit');
    await focusText(neighbor, editNeighbor);
    await input('η');
    const staleDraft = neighborBefore + 'ζη';
    assert.equal(await evaluate(ui(editNeighbor) + '.textContent'), staleDraft);
    await evaluate('window.pptxEditProbe.release()');
    await wait('.document-body[data-current-document-revision=' + quote(String(changed.revision)) + ']',
      'observe the changed original text revision without interrupting the draft');
    await commitSlideText(context);
    await wait(draftButton, 'retain the stale draft when the authored runs were changed');
    assert.equal((await adjacent(coldId)).text, newSource);
    assert.equal((await status(coldId)).cursor, changed.cursor);
    await ready(1, neighbor);
    await hit('show the conflicted draft', draftButton);
    await hit('show actions for the changed source', '.menu [role=menuitem][aria-haspopup="menu"]');
    await wait('.menu [role=menuitem][aria-label="继续编辑"]:disabled', 'disable applying stale text to changed native runs');
    await wait('.menu [role=menuitem][aria-label="复制草稿文字"]:not(:disabled)', 'retain independent access to the conflicted text');
    await shot('pptx-ui-029-changed-source-keeps-recoverable-text');
    await key('Escape', 27);
    await key('Escape', 27);
    await history('撤销');
    await until(async () => (await adjacent(coldId)).text === neighborBefore + 'ζ', 'restore the exact original runs through native history');
    await ready(1, neighbor);
    await hit('show the draft when its working source has been restored', draftButton);
    await hit('show recovery actions for the unchanged source', '.menu [role=menuitem][aria-haspopup="menu"]');
    await choose('继续编辑');
    await until(() => evaluate(ui(editNeighbor) + '?.textContent === ' + quote(staleDraft)), 'recover the preserved input after the original runs return');
    await key('Escape', 27);
    assert.equal((await adjacent(coldId)).text, neighborBefore + 'ζ');
    await until(async () => !await visible(draftButton), 'discard only the current unsent input on Escape');
    staleSource = { changedRevision: changed.revision, preserved: staleDraft, interveningModel: newSource };
  } finally { await removeProbe() }
  await toggleMax(false);
  await ready(1, neighbor);
  const beforeDiscard = readFileSync(join(project, drawingFile));
  await focusText(neighbor, editNeighbor);
  await input('κ');
  await inject(coldId, 'presentation.setShapeTextCharacters', 'reject');
  try {
    await evaluate(ui(tabTitle(drawingFile) + ' ~ .tab-close') + '.click()');
    await wait(closeDialog + ' button[aria-label="保存并关闭"]:disabled', 'ask before closing with an edit rejected during close');
    await hit('discard only the retained unsent text and close', closeDialog + ' button[aria-label="放弃"]');
    await until(async () => !await visible(tabTitle(drawingFile)), 'close the rejected draft after explicit discard');
  } finally { await removeProbe() }
  assert.deepEqual(readFileSync(join(project, drawingFile)), beforeDiscard);
  await openOffice(drawingFile, page(1));
  assert.equal((await adjacent(await activeDocument())).text, neighborBefore + 'ζ');
  assert.equal(await visible(draftButton), false);
  if (savedChecklistSamples) {
    copyFileSync(join(project, drawingFile), join(savedChecklistSamples, 'pptx-edit-recovered.pptx'));
    copyFileSync(join(project, tableFile), join(savedChecklistSamples, 'pptx-close-saved-cell.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-edit-recovery-proof.json'),
      JSON.stringify({ rejected, waitingSave, rejectedAngle, delayed, sameDocument, staleSource, edited, reopenedRotation: cold.rotation, stageAngle,
        savedCell: originalCell + 'ω' }, null, 2) + '\n');
  }
  await toggleMax(false);
  passed('PPTX-UI-029 text and number retry with a real late response in another document');
  passed('PPTX-UI-039 save waits for committed text and all close choices preserve the correct native file');
  passed('PPTX-UI-009 consecutive live typing and one native input transaction');
}
