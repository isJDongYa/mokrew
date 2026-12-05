import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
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
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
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

  await hit('open edit mode without leaving the selected slide', '.document-mode[aria-label="编辑"]');
  await until(async () => (await draft())?.readonly === false, 'the same note is editable');
  const ready = await status();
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

  const key = { key: 's', code: 'KeyS', windowsVirtualKeyCode: 83, modifiers: 4 };
  await call('Input.dispatchKeyEvent', { type: 'keyDown', ...key });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', ...key });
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
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, fixture), join(savedChecklistSamples, 'pptx-94-speaker-notes-desktop-reopened.pptx'));
  }
  passed('PPTX-R007','PPTX-E035');
  await toggleMax(false);
}
