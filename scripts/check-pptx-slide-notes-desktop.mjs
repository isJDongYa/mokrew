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
import { strFromU8, unzipSync } from 'fflate';

const fixture = 'pptx-94-native-notes-paragraph-navigation.pptx';
const part = 'ppt/notesSlides/notesSlide4.xml';
const repeated = 'Use the station identifier to confirm the handoff.';
const first = 'Speaker note 4 / Report the observation.\nRetain the sensor offset on its own line.';
const edited = 'Confirm the revised handoff on channel fourteen.';
const pane = '.office-notes:not([hidden])';
const notes = pane + ' textarea[aria-label="讲者备注"]';
const row = number => `${pane} button[data-note-paragraph="${number}"]`;
const reader = '.document-reading-controls:not([hidden])';
const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const paragraphs = xml => xml.match(/<a:p(?:\s[^>]*)?>.*?<\/a:p>/gsu);
export const pptxSlideNotesFixtures = ['regressions/' + fixture];

export async function checkPptxSlideNotesDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, savedChecklistSamples, shot, toggleMax, ui, until, valueOf } = context;
  const click = async (selector, goal) => {
    await until(() => evaluate(`Boolean(${ui(selector)})`), goal);
    await evaluate(`${ui(selector)}.scrollIntoView({ block: 'nearest', inline: 'nearest' })`);
    await mouseClick(selector);
  };
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const draft = () => evaluate(`(() => {
    const note = ${ui(notes)};
    return note && { text: note.value, selected: note.value.slice(note.selectionStart, note.selectionEnd),
      start: note.selectionStart, end: note.selectionEnd, focused: document.activeElement === note, readonly: note.readOnly };
  })()`);
  const jump = async (number, expected) => {
    await valueOf(reader + ' input[aria-label="页码"]', String(number));
    await until(() => evaluate(`Boolean(${ui(page(number))}) && ${ui(notes)}?.value.startsWith(${JSON.stringify(expected)})`),
      `show rendered notes for slide ${number}`);
  };
  const select = async (index, expected, start) => {
    await click(row(index), `activate speaker note ${index}`);
    const current = await until(async () => {
      const found = await draft();
      return found?.focused && found.selected === expected && found.start === start ? found : undefined;
    }, `focus exact native note item ${index}`);
    assert.equal(current.end, start + expected.length);
    assert.equal(await evaluate(`${ui(row(index))}.getAttribute('aria-current')`), 'true');
    return current;
  };
  const showNotes = async () => {
    if (!(await evaluate(`Boolean(${ui(notes)})`))) await hit('show the speaker notes', reader + ' button[aria-label="显示讲者备注"]');
  };

  const original = unzipSync(readFileSync(join(project, fixture)));
  const initial = [first, '', repeated, repeated].join('\n');
  const savedText = [first, '', repeated, edited].join('\n');
  await resize(1510, 930);
  await openOffice(fixture, '.document-body .slide-surface');
  await showNotes();
  await jump(4, 'Speaker note 4');
  const clean = await status();
  assert.equal((await draft()).text, initial);
  assert.equal((await select(1, first, 0)).readonly, true);
  await select(2, '', first.length + 1);
  await select(3, repeated, initial.indexOf(repeated));
  await select(4, repeated, initial.lastIndexOf(repeated));
  assert.equal((await status()).revision, clean.revision);
  assert.equal((await status()).dirty, false);
  await shot('checklist-pptx-94-speaker-note-duplicate-item-selected');
  const size = () => evaluate(`${ui(pane)}.getBoundingClientRect().height`);
  const measurements = () => evaluate(`(() => {
    const note = ${ui(notes)};
    const canvas = ${ui('.document-body')};
    return { note: note.scrollTop, scrollable: note.scrollHeight - note.clientHeight, canvas: canvas.scrollTop };
  })()`);
  await evaluate(`void (${ui(notes)}.scrollTop = 0)`);
  const beforeScroll = await measurements();
  assert.ok(beforeScroll.scrollable > 20);
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...await mousePoint(notes), deltaY: 150, deltaX: 0 });
  const scrolled = await until(async () => {
    const current = await measurements();
    return current.note > 15 && current;
  }, 'scroll inside the speaker note independently');
  assert.equal(scrolled.canvas, beforeScroll.canvas);
  const divider = pane + ' [role="separator"][aria-label="调整备注窗格高度"]';
  const originalHeight = await size();
  const resizeNotes = async (delta, cancel) => {
    const from = await mousePoint(divider);
    const to = { x: from.x, y: from.y - delta };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, buttons: 1 });
    await until(async () => Math.abs(await size() - originalHeight - delta) <= 2, 'resize the actual notes divider while dragging');
    if (cancel) for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    }
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
  };
  await resizeNotes(62, true);
  assert.equal(await size(), originalHeight);
  await resizeNotes(62, false);
  const resized = await size();
  assert.equal(resized, originalHeight + 62);
  await evaluate(ui(divider) + '.focus()');
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', {
    type, key: 'ArrowDown', code: 'ArrowDown', windowsVirtualKeyCode: 40,
  });
  const keyboardHeight = await size();
  assert.equal(keyboardHeight, resized - 16);
  assert.equal(await evaluate(ui(divider) + '.getAttribute("aria-valuenow")'), String(keyboardHeight));
  assert.equal((await status()).revision, clean.revision);
  await shot('pptx-012-independent-notes-divider');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    const result = { originalHeight, resized, keyboardHeight, scrolled, unchangedCanvasScroll: beforeScroll.canvas };
    writeFileSync(join(savedChecklistSamples, 'pptx-012-notes-divider-proof.json'), JSON.stringify(result, null, 2) + '\n');
  }

  await hit('open edit mode without leaving the selected slide', '.document-mode[aria-label="编辑"]');
  await until(async () => (await draft())?.readonly === false, 'the same note is editable');
  const ready = await status();
  const noteKey = async (key, windowsVirtualKeyCode, modifiers = 0, command) => {
    const event = { key, code: key.length === 1 ? 'Key' + key.toUpperCase() : key, windowsVirtualKeyCode, modifiers };
    await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...event, ...(command ? { commands: [command] } : {}) });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...event });
  };
  const platformModifier = process.platform === 'darwin' ? 4 : 2;
  const shapes = (await model()).slides[3].elements.map(element => element.id);
  await select(4, repeated, initial.lastIndexOf(repeated));
  await noteKey('a', 65, platformModifier, 'SelectAll');
  assert.equal((await draft()).selected, initial);
  await noteKey('c', 67, platformModifier, 'Copy');
  await until(async () => await evaluate('navigator.clipboard.readText()') === initial, 'copy the focused notes to the system clipboard');
  await noteKey('Backspace', 8);
  await until(async () => (await draft()).text === '', 'delete only the selected note text');
  assert.equal((await status()).revision, ready.revision);
  assert.deepEqual((await model()).slides[3].elements.map(element => element.id), shapes);
  await noteKey('z', 90, platformModifier, 'Undo');
  await until(async () => (await draft()).text === initial, 'undo the in-pane deletion with the note still focused');
  assert.equal((await status()).revision, ready.revision);
  await select(4, repeated, initial.lastIndexOf(repeated));
  await call('Input.insertText', { text: edited });
  await until(async () => (await draft()).text === savedText, 'the chosen duplicate becomes the in-pane draft');
  await select(1, first, 0);
  await select(3, repeated, savedText.indexOf(repeated));
  await select(4, edited, savedText.lastIndexOf(edited));
  assert.equal((await status()).revision, ready.revision, 'moving between note items leaves the working draft uncommitted');
  assert.equal((await status()).dirty, false);
  assert.equal((await model()).slides[3].notes.text, initial);
  await shot('checklist-pptx-94-speaker-note-draft-selected');

  await noteKey('s', 83, platformModifier);
  await until(async () => strFromU8(unzipSync(readFileSync(join(project, fixture)))[part]).includes(edited),
    'saving from the focused note writes its pending native edit');
  await until(async () => !(await status()).dirty && (await model()).slides[3].notes.text === savedText,
    'the editor reloads the saved speaker note');
  const saved = unzipSync(readFileSync(join(project, fixture)));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(original).filter(name => Buffer.compare(original[name], saved[name]) !== 0), [part]);
  const authored = paragraphs(strFromU8(original[part]));
  const updated = paragraphs(strFromU8(saved[part]));
  assert.equal(updated.length, 4);
  assert.deepEqual(updated.slice(0, 3), authored.slice(0, 3));
  assert.match(updated[3], new RegExp(edited.replace('.', '\\.')));

  await reopenSavedOffice(fixture, '.document-body .slide-surface');
  await showNotes();
  await jump(4, 'Speaker note 4');
  assert.equal((await draft()).text, savedText);
  await select(4, edited, savedText.lastIndexOf(edited));
  await shot('checklist-pptx-94-speaker-note-reopened');
  await jump(2, 'Speaker note 2 / Compare the gate readings.');
  assert.equal((await draft()).text, 'Speaker note 2 / Compare the gate readings.\n' + repeated);
  await jump(4, 'Speaker note 4');
  const show = '.office-slideshow[open]';
  const audience = show + ' .office-slideshow-stage';
  const slideId = (await model()).slides[3].id;
  await mouseClick(reader + ' button[aria-label="从当前页放映"]');
  await until(() => evaluate(ui(audience) + '?.dataset.slideId === ' + JSON.stringify(slideId)), 'show the actual edited slide to the audience');
  assert.equal(await evaluate(ui(audience) + '.textContent.includes(' + JSON.stringify(edited) + ')'), false);
  await shot('pptx-012-saved-slide-audience-no-notes');
  await hit('close the read-only audience view', show + ' button[aria-label="关闭"]');
  await hit('open the native editor for the notes-page check', '.document-mode[aria-label="编辑"]');
  await hit('open the View tab', '.document-ribbon [role="tab"][aria-label="视图"]');
  await hit('open the actual notes page for the selected slide', '.document-ribbon button[aria-label="备注页"]');
  const notesPage = '.office-slide-notes-page[open]';
  await until(() => evaluate(ui(notesPage + ' textarea.office-slide-notes-page-text') + '?.value === ' + JSON.stringify(savedText)),
    'read the saved notes on their native notes page');
  await shot('pptx-012-saved-notes-page');
  await hit('close the native notes page', notesPage + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, fixture), join(savedChecklistSamples, 'pptx-94-speaker-notes-desktop-reopened.pptx'));
  }
  passed('PPTX-R007','PPTX-E035');
  passed('PPTX-012 independent scrolling and divider, notes page, saved notes and audience isolation');
  passed('PPTX-UI-026 select all, copy, delete and undo belong to the focused note; save commits its pending native text');
  await toggleMax(false);
}
