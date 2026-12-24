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
import { createHash } from 'node:crypto';
import { constants, copyFileSync, existsSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t007SaveAsFixtures = ['docx-02-mixed-sections.docx'];

const digest = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const paper = '.document-body .office-page';
const fileMenu = '.document-ribbon:not([hidden]) .office-file-menu';
const overwrite = 'dialog.word-replace-file[open]';
const heading = w => w.blocks[0].text;
const sectionLayout = w => w.sections.map(({ startBlockIndex, endBlockIndex, pageLayout }) =>
  ({ startBlockIndex, endBlockIndex, pageLayout }));
const restOfDocument = w => w.blocks.slice(1).map(({ type, text, styleId }) => ({ type, text, styleId }));

export async function checkDocxT007SaveAs(context) {
  const { resize, evaluate, ui, mouseClick, waitForFolder, until, shot, passed, activeDocument,
    project, mediaFixture, saveDocument, reopenSavedOffice } = context;
  const { scenario, observe, word, status, clickGlyph, cursor, typing, roundtrip, record,
    picker, press, expect } = localDocxDriver(context);
  const [name] = t007SaveAsFixtures;
  const source = join(mediaFixture, '__echoink_document_fixtures__', 'docx', name);
  const copy = join(project, name);
  const sourceHash = digest(source);
  const identity = path => [statSync(path).dev, statSync(path).ino];
  assert.notDeepEqual(identity(copy), identity(source), 'the file tree must hold an isolated copy');
  assert.equal(digest(copy), sourceHash);

  const stem = 'DOCX-T007-另存';
  const renamed = stem + '.docx';
  const occupied = 'DOCX-T007-已有.docx';
  const first = join(project, renamed);
  const destination = join(project, occupied);
  const checkNoOutput = () => {
    for (const suffix of ['', '.docx', '.docx.docx']) assert.equal(existsSync(join(project, stem + suffix)), false);
  };
  checkNoOutput();
  copyFileSync(copy, destination, constants.COPYFILE_EXCL);
  await resize(1760, 980);
  await scenario(name);
  const id = await activeDocument();
  const initial = await word();
  const start = await status();
  assert.equal(start.path, copy);
  assert.equal(start.dirty, false);
  assert.deepEqual(initial.sections.map(s => s.pageLayout.orientation), ['portrait', 'landscape', 'portrait']);
  const title = paper + ' p[data-paragraph="' + initial.blocks[0].id + '"]';
  const fileInput = picker + ' .path-picker-details input';
  const saveAs = picker + ' .path-picker-accept:enabled';
  const cancelPicker = picker + ' button[aria-label="取消"]:enabled';
  const selectedName = () => evaluate(ui(fileInput) + '.value');
  const painted = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  const click = async selector => {
    await observe(selector);
    await painted();
    await mouseClick(selector);
  };
  const closed = selector => until(() => evaluate('!' + ui(selector)), 'dismiss ' + selector);
  const openPicker = async (current, requested, showDefault=false) => {
    await click(fileMenu);
    await click('[role=menuitem][aria-label="另存为"]');
    await waitForFolder(project);
    assert.equal(await selectedName(), current);
    if (showDefault) await shot('t007-default-name');
    await evaluate(ui(fileInput) + '.select()');
    await typing(requested);
    assert.equal(await selectedName(), requested);
  };
  const owner = async (filename, dirty, index) => {
    const state = await status();
    assert.equal(await activeDocument(), id);
    assert.equal(state.path, join(project, filename));
    assert.equal(state.cursor, index);
    assert.equal(state.dirty, dirty);
    assert.equal(await evaluate('document.querySelector("[data-view=document] .tab[data-active=true] button.title")?.ariaLabel'), filename);
  };
  const savedAs = async (filename, index) => {
    await closed(picker);
    await until(async () => (await status()).path === join(project, filename), 'retarget the active DOCX');
    await observe(title);
    await painted();
    await owner(filename, false, index);
    assert.equal(existsSync(join(project, filename + '.docx')), false);
  };
  const prompt = async () => {
    await click(saveAs);
    await observe(overwrite);
    assert.ok((await evaluate(ui(overwrite) + '.textContent')).includes(destination));
    assert.equal(await evaluate('document.activeElement.ariaLabel'), '取消');
  };

  await clickGlyph(title, 2);
  await openPicker(name, stem, true);
  await shot('t007-default-folder-and-extension');
  await click(cancelPicker);
  await closed(picker);
  checkNoOutput();
  await owner(name, false, start.cursor);
  assert.equal(heading(await word()), heading(initial));
  await openPicker(name, stem);
  await click(saveAs);
  await savedAs(renamed, start.cursor);
  assert.equal(existsSync(join(project, stem)), false);
  assert.equal(digest(first), sourceHash);
  await shot('t007-renamed');

  const insert = async (marker, before) => {
    await clickGlyph(title, 2);
    assert.equal((await cursor()).offset, 2);
    const expected = before.slice(0, 2) + marker + before.slice(2);
    await typing(marker);
    await until(async () => heading(await word()) === expected, 'edit on the paper in ' + (await status()).path);
    await roundtrip(w => heading(w) === before, w => heading(w) === expected);
    await expect(title, expected);
    return expected;
  };
  const pending = await insert('甲', heading(initial));
  const changed = (await status()).cursor;
  await owner(renamed, true, changed);
  await openPicker(renamed, occupied);
  await prompt();
  await shot('t007-confirm-overwrite');
  await press('Escape', 'Escape', 27);
  await closed(overwrite);
  await observe(saveAs);
  assert.equal(await selectedName(), occupied);
  assert.equal(digest(destination), sourceHash);
  await prompt();
  await click(overwrite + ' button[aria-label="取消"]');
  await closed(overwrite);
  assert.equal(await selectedName(), occupied);
  await shot('t007-declined-overwrite');
  await click(cancelPicker);
  await closed(picker);
  await owner(renamed, true, changed);
  assert.equal(heading(await word()), pending);
  assert.equal(digest(first), sourceHash);
  assert.equal(digest(destination), sourceHash);

  await openPicker(renamed, occupied);
  await prompt();
  await click(overwrite + ' button[aria-label="替换"]');
  await savedAs(occupied, changed);
  const replacedHash = digest(destination);
  assert.notEqual(replacedHash, sourceHash);
  assert.equal(digest(first), sourceHash);
  await expect(title, pending);
  await shot('t007-replaced');
  const finalTitle = await insert('乙', pending);
  await owner(occupied, true, changed + 1);
  await saveDocument();
  await owner(occupied, false, changed + 1);
  assert.notEqual(digest(destination), replacedHash);
  const edited = await word();
  await reopenSavedOffice(occupied, title);
  const reopened = await word();
  assert.equal(heading(reopened), finalTitle);
  assert.equal(reopened.blocks[0].styleId, initial.blocks[0].styleId);
  assert.ok(reopened.blocks[0].runs.filter(run => run.text).every(run =>
    run.fontSize === initial.blocks[0].runs[0].fontSize && run.color === initial.blocks[0].runs[0].color));
  assert.deepEqual(restOfDocument(reopened), restOfDocument(initial));
  assert.deepEqual(sectionLayout(reopened), sectionLayout(initial));
  assert.deepEqual(edited.blocks.map(p => p.text), reopened.blocks.map(p => p.text));
  await expect(title, finalTitle);
  await shot('t007-reopened');
  for (const file of [source, copy, first]) assert.equal(digest(file), sourceHash);
  record('t007-save-as', occupied, { name, sourceHash, defaultDirectory:project, renamed, occupied, replacedHash,
    savedHash:digest(destination), initialTitle:heading(initial), pending, finalTitle, sectionLayout:sectionLayout(reopened),
    cancelWithoutFile:true, promptDismissed:['Escape','取消'], subsequentSaveOnlyTo:occupied });
  passed('DOCX-T-007');
}
