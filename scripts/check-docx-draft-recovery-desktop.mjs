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
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const draftFile = 'docx-84-basin-draft-recovery.docx';
const externalFile = 'docx-84-basin-noncontinuous-copy-source.docx';
export const draftRecoveryFixtures = [draftFile, externalFile];
const draftTarget = 'docx-84-basin-draft-recovery-reviewed.docx';
const draft = 'Await the newly signed calibration slip.';
const externalTitle = 'Supply route annotation';
const newerTitle = 'Revised external route annotation';
const originalTitle = 'Copied content register';
const paper = '.office-page[data-document-page="1"]';
const gate = '.word-draft-gate';
const proceed = gate + ' button[aria-label="打开本地草稿"]';
const compare = '.word-compare-dialog[aria-label="磁盘版本冲突"][open]';
const tab = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';

export async function checkDocxDraftRecovery({ openOffice, reopenSavedOffice, activeDocument, evaluate, until, shot,
  passed, hit, click, toggleMax, resize, project, savedChecklistSamples, host, ui, waitForForm, valueOf }) {
  const path = join(project, draftFile);
  const status = id => host.runtime.dispatch('document.status', { id });
  const contains = (selector, ...words) => until(() => evaluate(
    JSON.stringify(words) + '.every(word => ' + ui(selector) + '?.innerText.includes(word))'), words.join(', ') + ' are present');
  async function switchTab(name) {
    await hit('switch to ' + name, tab(name));
    const active = '.tab[data-active=true] button.title[aria-label=' + JSON.stringify(name) + ']';
    await until(() => evaluate('Boolean(' + ui(active) + ')'), name + ' is the active file tab');
  }

  await resize(1560, 960);
  await openOffice(draftFile, paper);
  const original = readFileSync(path);
  const originalId = await activeDocument();
  const base = await status(originalId);
  await hit('edit the native Word source before its external version changes', 'button.document-mode[aria-label="编辑"]');
  await hit('activate Insert', '[role=tab][aria-label="插入"]');
  await hit('insert an unsaved native paragraph', '.document-ribbon button[aria-label="插入段落"]');
  await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'the paragraph editor appears');
  await valueOf('.form-popover textarea', draft);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  await contains(paper, originalTitle, draft);
  assert.equal((await status(originalId)).dirty, true);
  assert.deepEqual(original, readFileSync(path));

  await toggleMax(false);
  await openOffice(externalFile, paper);
  await contains(paper, externalTitle);
  await switchTab(draftFile);
  await contains(paper, originalTitle, draft);
  assert.ok(await evaluate('!' + ui(gate)));
  await switchTab(externalFile);
  await contains(paper, externalTitle);

  copyFileSync(join(project, externalFile), path);
  const external = readFileSync(path);
  await switchTab(draftFile);
  await contains(gate, '源文件已变更', draftFile);
  assert.ok(await evaluate('!' + ui(paper)), 'the cached draft is not restored before source validation and approval');
  assert.equal(await evaluate('document.activeElement === ' + ui(proceed)), true);
  const afterDiskChange = await status(originalId);
  assert.equal(afterDiskChange.version, base.version);
  assert.equal(afterDiskChange.dirty, true);
  await shot('docx-84-source-revision-before-draft-restore');
  await evaluate('window.__verifiedWordDraftGate = ' + ui(gate));

  const revised = unzipSync(external);
  const main = strFromU8(revised['word/document.xml']);
  assert.ok(main.includes(externalTitle));
  revised['word/document.xml'] = strToU8(main.replace(externalTitle, newerTitle));
  const currentExternal = Buffer.from(zipSync(revised));
  writeFileSync(path, currentExternal);
  await hit('acknowledge the first observed changed source', proceed);
  await until(() => evaluate('Boolean(' + ui(gate) + ' && ' + ui(gate) + ' !== window.__verifiedWordDraftGate)'),
    'source revision is checked again and the newer disk version requires confirmation');
  assert.ok(await evaluate('!' + ui(paper)));
  await evaluate('delete window.__verifiedWordDraftGate');
  await hit('open the local draft after the newer revision is checked', proceed);
  await contains(paper, originalTitle, draft);
  assert.equal(await activeDocument(), originalId);
  assert.equal((await status(originalId)).dirty, true);
  assert.deepEqual(readFileSync(path), currentExternal);

  await hit('try to save the restored Word draft at its original source path', '.office-quick-actions button[aria-label="保存"]');
  await contains(compare, '磁盘版本');
  await contains(compare + ' .word-compare-excerpts', draft, newerTitle);
  assert.deepEqual(readFileSync(path), currentExternal);
  await hit('save the restored draft to a separate native Word file', compare + ' button[aria-label="保存审阅副本"]');
  const picker = '.path-picker[open]';
  const accept = picker + ' .path-picker-accept:not(:disabled)';
  await until(() => evaluate('Boolean(' + ui(accept) + ')'), 'the independent native save copy picker appears');
  assert.equal(await evaluate(ui(picker + ' .path-picker-details input') + '.value'), draftTarget);
  await click(accept);
  await until(() => evaluate('Boolean(' + ui('.tab[data-active=true] button.title[aria-label="' + draftTarget + '"]') + ' && ' + ui(paper) + ')'),
    'the separate saved draft opens');
  await contains(paper, originalTitle, draft);
  assert.deepEqual(readFileSync(path), currentExternal);
  const saved = join(project, draftTarget);
  const archive = unzipSync(readFileSync(saved));
  const xml = strFromU8(archive['word/document.xml']);
  assert.ok(xml.includes(originalTitle) && xml.includes(draft) && !xml.includes(newerTitle));
  await toggleMax(false);
  await evaluate(ui('select[aria-label="文件工作区"]') + '.dispatchEvent(new Event("change", { bubbles: true }))');
  await until(() => evaluate('Boolean(' + ui('.file-row[aria-label="' + draftTarget + '"]') + ')'), 'the saved copy appears in the refreshed file tree');
  await toggleMax(true);
  await reopenSavedOffice(draftTarget, paper);
  await contains(paper, originalTitle, draft);
  assert.deepEqual(readFileSync(path), currentExternal);
  if (savedChecklistSamples) copyFileSync(saved, join(savedChecklistSamples, 'docx-stale-source-recovered-copy.docx'));
  await shot('docx-84-reopened-native-draft-copy');
  passed('DOCX-E022');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkDocxSessionDraft({ openOffice, reopenSavedOffice, activeDocument, saveDocument, evaluate, until,
  shot, passed, hit, click, toggleMax, resize, project, savedChecklistSamples, host, ui, waitForForm, valueOf, workspace }) {
  const path = join(project, draftFile);
  const before = readFileSync(path);
  const first = await host.runtime.dispatch('session.new', { name: 'Word draft owner', workspace: workspace.id });
  const second = await host.runtime.dispatch('session.new', { name: 'Word draft in another conversation', workspace: workspace.id });
  const rail = view => '#activity [data-rail-view=' + JSON.stringify(view) + ']';
  const panel = view => '[data-window=' + JSON.stringify(view) + ']';
  const activate = async view => {
    if (!(await evaluate('Boolean(' + ui(panel(view)) + ')'))) await hit('open the ' + view + ' panel', rail(view));
    await until(() => evaluate('Boolean(' + ui(panel(view)) + ')'), 'the ' + view + ' panel opens');
  };
  const showChat = async session => {
    await activate('sessions');
    const collapsed = '[data-workspace=' + JSON.stringify(workspace.id) + '] .tree-label[aria-expanded=false]';
    if (await evaluate('Boolean(' + ui(collapsed) + ')')) await click(collapsed);
    const label = '[data-session=' + JSON.stringify(session.id) + '] .tree-label';
    await hit('open ' + session.name, label);
    await until(() => evaluate(ui('[data-window=session] .window-title') + '?.textContent === ' + JSON.stringify(session.name)),
      session.name + ' owns the current editor');
  };
  const contains = (value, expected = true) => until(() => evaluate(
    ui(paper) + '?.innerText.includes(' + JSON.stringify(value) + ') === ' + expected), value + (expected ? ' is rendered' : ' is absent'));
  const dirty = id => host.runtime.dispatch('document.status', { id }).then(status => status.dirty);

  await resize(1560, 960);
  await showChat(first);
  await activate('files');
  await openOffice(draftFile, paper);
  await contains(originalTitle);
  const firstId = await activeDocument();
  await hit('edit the first conversation’s native Word document', 'button.document-mode[aria-label="编辑"]');
  await hit('activate Insert', '[role=tab][aria-label="插入"]');
  await hit('insert a paragraph into the first conversation’s draft', '.document-ribbon button[aria-label="插入段落"]');
  await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'the Word paragraph editor opens');
  await valueOf('.form-popover textarea', draft);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  await contains(draft);
  assert.equal(await dirty(firstId), true);
  assert.deepEqual(readFileSync(path), before);

  await toggleMax(false);
  await showChat(second);
  await activate('files');
  await openOffice(draftFile, paper);
  const secondId = await activeDocument();
  assert.equal(secondId, firstId, 'the desktop editor uses one native draft per local file');
  await contains(originalTitle);
  await contains(draft);
  assert.equal(await dirty(secondId), true);
  assert.deepEqual(readFileSync(path), before);
  await shot('docx-84-second-conversation-shared-draft');

  await toggleMax(false);
  await openOffice(externalFile, paper);
  assert.notEqual(await activeDocument(), firstId);
  await contains(externalTitle);
  await contains(draft, false);
  await hit('return to the unsaved local file tab', tab(draftFile));
  await contains(draft);
  assert.equal(await activeDocument(), firstId);
  assert.deepEqual(readFileSync(path), before);

  await toggleMax(false);
  await showChat(first);
  await activate('files');
  await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'the first editor returns to edit mode');
  await contains(draft);
  assert.equal(await activeDocument(), firstId);
  assert.equal(await dirty(firstId), true);
  assert.deepEqual(readFileSync(path), before);
  await toggleMax(true);
  await shot('docx-84-original-conversation-draft');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(path))['word/document.xml']);
  assert.ok(xml.includes(draft));
  await reopenSavedOffice(draftFile, paper);
  await contains(draft);
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'docx-session-draft-reopened.docx'));
  await shot('docx-84-conversation-draft-saved-reopened');
  passed('DOCX-UI-039-shared-local-draft-and-separate-file-tabs');

  await toggleMax(false);
  await activate('sessions');
  await hit('restore the workspace home', '[data-workspace=' + JSON.stringify(workspace.id) + '] .tree-create');
  await activate('files');
  await resize(1280, 900);
}
