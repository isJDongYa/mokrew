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

export const reviewerFixtures = ['docx-91-reviewer-presence-register.docx'];

export async function checkDocxReviewers({ openOffice, reopenSavedOffice, saveDocument, activeDocument, host,
  evaluate, until, shot, passed, hit, click, toggleMax, resize, project, savedChecklistSamples, ui }) {
  const [fixture] = reviewerFixtures;
  const paper = '.document-body .office-page';
  const dialog = '.office-inspection-dialog[open]';
  const title = 'Reviewer Presence Register';
  const identity = 'S-1-5-21-91-91-91-1104';
  const peoplePath = 'word/review/panel-people.xml';
  const person = author => dialog + ' [data-word-person-author=' + JSON.stringify(author) + ']';
  const original = readFileSync(join(project, fixture));
  const word = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
  const edit = async () => {
    const activeRibbon = '.document-ribbon:not([hidden])';
    if (!await evaluate('Boolean(' + ui(activeRibbon) + ')')) {
      await hit('Enter Word editor', 'button.document-mode[aria-label="编辑"]');
    }
    await until(() => evaluate('Boolean(' + ui(activeRibbon + ' [role="tab"][aria-label="审阅"]') + ')'), 'The editing ribbon is active');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const inspect = async () => {
    const fileMenu = '.document-ribbon:not([hidden]) .office-file-menu';
    await hit('Open Word file commands', fileMenu);
    try { await hit('Inspect the native Word document', '[role=menuitem][aria-label="检查文档"]') }
    catch (error) {
      await shot('docx-91-inspect-command-diagnostic');
      console.log(await evaluate('Array.from(document.querySelectorAll("[role=menuitem]"),item=>item.getAttribute("aria-label"))'));
      throw error;
    }
    const originalReviewer = person('Nora Lew'), localReviewer = person('Inez Ramos');
    await until(() => evaluate('Boolean(' + ui(originalReviewer) + ' && ' + ui(localReviewer) + ')'), 'Both native author records paint in the Word inspector');
    const reviewers = await evaluate('[' + ui(originalReviewer) + ', ' + ui(localReviewer)
      + '].map(node => Array.from(node.children, child => child.textContent))');
    const changeCount = (await word()).revisions.filter(change => change.author === 'Nora Lew').length;
    assert.ok(changeCount >= 5);
    assert.deepEqual(reviewers, [['Nora Lew', '0 条批注 · ' + changeCount + ' 项修订', 'AD · ' + identity],
      ['Inez Ramos', '1 条批注 · 0 项修订']]);
    assert.ok(await evaluate(ui(dialog) + '.innerText.includes(' + JSON.stringify(peoplePath) + ')'));
    await evaluate(ui(originalReviewer) + '.scrollIntoView({ block: "center" })');
  };
  const closeInspection = async () => {
    await click(dialog + ' button[aria-label="关闭"]');
    await until(() => evaluate('!' + ui(dialog)), 'Word inspection is dismissed');
  };

  await resize(1550, 960);
  await openOffice(fixture, paper);
  await until(() => evaluate(ui(paper) + '?.innerText.includes(' + JSON.stringify(title) + ')'), 'The source reviewer register renders');
  const originalPeople = (await word()).people;
  assert.deepEqual(originalPeople.records, [
    { author: 'Nora Lew', presence: { providerId: 'AD', userId: identity } }, { author: 'Inez Ramos' },
  ]);
  await edit();
  await inspect();
  await shot('docx-91-native-reviewer-directory');
  await closeInspection();
  await hit('Select review tools', '[role=tab][aria-label="审阅"]');
  await hit('Open the comment pane', '.document-ribbon:not([hidden]) button[aria-label="批注窗格"]');
  await hit('Locate Inez Ramos’s authored comment', '[data-word-comment-locate="0"]');
  await hit('Resolve the native comment', '[data-word-comment-resolve="0"]:not(:disabled)');
  await until(async () => (await word()).comments.some(comment => comment.author === 'Inez Ramos' && comment.resolved),
    'The native review edit preserves the comment author');
  await saveDocument();
  const saved = readFileSync(join(project, fixture));
  const openedParts = unzipSync(original), savedParts = unzipSync(saved);
  assert.deepEqual(savedParts[peoplePath], openedParts[peoplePath]);
  assert.match(Buffer.from(savedParts['word/_rels/document.xml.rels']).toString(), /Id="rReviewPeople91"[^>]*Target="review\/panel-people.xml"/u);
  assert.match(Buffer.from(savedParts['word/commentsExtended.xml']).toString(), /w15:done="1"/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-91-reviewer-records-reopened.docx'), saved);
  }

  await reopenSavedOffice(fixture, paper);
  const reopened = await word();
  assert.deepEqual(reopened.people, originalPeople);
  assert.ok(reopened.comments.some(comment => comment.author === 'Inez Ramos' && comment.resolved));
  await edit();
  await inspect();
  await shot('docx-91-reviewer-directory-reopened');
  await closeInspection();
  await toggleMax(false);
  passed('DOCX-P237');
}
