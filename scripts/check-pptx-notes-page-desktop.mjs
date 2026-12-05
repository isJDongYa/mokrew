import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const fixture = 'pptx-94-native-notes-paragraph-navigation.pptx';
const part = 'ppt/notesSlides/notesSlide4.xml';
const first = 'Speaker note 4 / Report the observation.\nRetain the sensor offset on its own line.';
const repeated = 'Use the station identifier to confirm the handoff.';
const revised = 'Confirm the print copy after the handoff.';
const original = [first, '', repeated, repeated].join('\n');
const expected = [first, '', repeated, revised].join('\n');
const paper = '.office-slide-notes-page[open] .slide-surface[data-slide-print-layout="notes"]';
const notes = paper + ' textarea[aria-label="讲者备注"]';
const ribbon = '.document-ribbon:not([hidden])';
const action = label => `${ribbon} button[aria-label="${label}"]:not(:disabled)`;
const page = number => `.document-body .slide-surface[data-document-page="${number}"]:not([hidden])`;
const paragraphs = xml => xml.match(/<a:p(?:\s[^>]*)?>.*?<\/a:p>/gsu);

export const pptxNotesPageFixtures = ['regressions/' + fixture];

export async function checkPptxNotesPageDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const openPage = async () => {
    await hit('open View ribbon', '[role=tab][aria-label="视图"]');
    await hit('open the actual speaker notes paper', action('备注页'));
    await until(() => evaluate(`Boolean(${ui(notes)}) && Boolean(${ui(paper + ' .slide-surface')})`),
      'the paper displays the native slide thumbnail and the editable note box');
  };
  const read = () => evaluate(`${ui(notes)}?.value`);
  const editSlide = async number => {
    await hit('enter presentation editor', 'button.document-mode[aria-label="编辑"]');
    await hit(`select slide ${number}`, `.office-nav [data-slide-number="${number}"]`);
    await until(() => evaluate(`Boolean(${ui(page(number))})`), 'the selected slide is rendered');
  };
  const nativeDeck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const path = join(project, fixture);
  const source = unzipSync(readFileSync(path));
  const before = paragraphs(strFromU8(source[part]));

  await resize(1540, 1000);
  await openOffice(fixture, page(1));
  await editSlide(4);
  await openPage();
  assert.equal(await read(), original);
  await mouseClick(notes);
  await evaluate(`${ui(notes)}.setSelectionRange(${original.lastIndexOf(repeated)}, ${original.length})`);
  await call('Input.insertText', { text: revised });
  await until(async () => await read() === expected, 'trusted keyboard entry replaces only the final duplicate paragraph');
  assert.equal((await nativeDeck()).slides[3].notes.text, original);
  await shot('checklist-pptx-94-notes-page-typed-draft');
  await hit('apply speaker note through the paper toolbar', '.office-slide-notes-page[open] button[aria-label="应用备注"]');
  await until(async () => {
    const slide = (await nativeDeck()).slides[3];
    return slide.notes.text === expected && slide.notes.paragraphs.length === 4;
  }, 'native AST keeps the soft break, blank and duplicate paragraphs');
  await until(() => evaluate('!' + ui(paper)), 'the applied notes have refreshed the editor and closed the modal');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
  assert.deepEqual(Object.keys(source).filter(name => Buffer.compare(source[name], saved[name]) !== 0), [part]);
  const edited = paragraphs(strFromU8(saved[part]));
  assert.deepEqual(edited.slice(0, 3), before.slice(0, 3));
  assert.match(edited[0], /<a:br(?:\s|\/|>)/u);
  assert.match(edited[3], /Confirm the print copy after the handoff/u);

  await reopenSavedOffice(fixture, page(1));
  await editSlide(4);
  await openPage();
  assert.equal(await read(), expected);
  await shot('checklist-pptx-94-notes-page-saved-reopened');
  await hit('close saved notes page', '.office-slide-notes-page[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(path, join(savedChecklistSamples, 'pptx-94-notes-page-desktop-reopened.pptx'));
  }
  passed('PPTX-E340');
}
