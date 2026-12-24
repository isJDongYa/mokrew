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
import { bodyTitle, coverPageFixtures, coverTitle, replacementTitle } from './docx-cover-page-cases.mjs';

export { coverPageFixtures };

export async function checkDocxCoverPage(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, waitForForm, resize, project,
    savedChecklistSamples, toggleMax, ui, valueOf } = context;
  const [name] = coverPageFixtures;
  const q = JSON.stringify;
  const paper = '.document-body .office-page';
  const cover = paper + '[data-document-page="1"]';
  const content = paper + '[data-document-page="2"]';
  const option = 'dialog.word-settings [aria-label="封面文档部件"]';
  const openTab = async (tab='插入') => {
    if (!await evaluate('Boolean('+ui('.document-ribbon:not([hidden])')+')')) await hit('Edit Word', 'button.document-mode[aria-label="编辑"]');
    await hit('Open '+tab+' ribbon', '[role=tab][aria-label="'+tab+'"]');
  };
  const choose = async label => {
    await hit('Open the document’s native cover gallery', '.document-ribbon button[aria-label="封面"]:not(:disabled)');
    await until(() => evaluate('Boolean(' + ui(option) + ')'), 'The native cover gallery dropdown appears');
    const options = await evaluate(`Object.fromEntries([...${ui(option)}.options].map(item => [item.text, item.value]))`);
    assert.deepEqual(Object.keys(options), ['Dock intake cover', 'Follow-up cover']);
    await valueOf(option, options[label]);
    await hit('Apply native cover','dialog.word-settings button[type=submit]');
    await until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'Cover dialog closed after insertion');
  };
  const checkPaper = async (title, picture) => {
    await until(() => evaluate(`(() => {
      const first = ${ui(cover)}, second = ${ui(content)};
      if (document.querySelectorAll(${q(paper)}).length !== 2 || !first?.innerText.includes(${q(title)})
        || !second?.innerText.includes(${q(bodyTitle)})) return false;
      const image = first.querySelector('img');
      return ${picture} ? image?.naturalWidth === 360 && image.naturalHeight === 120 && image.getBoundingClientRect().width > 200 : !image;
    })()`), 'The inserted cover renders on its own page with original body on the second page');
  };
  const proof = (name, bytes) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, name), bytes);
  };
  await resize(1680, 1050);
  await openOffice(name, '.office-page');
  const path = join(project, name);
  const baseline = unzipSync(readFileSync(path));
  assert.equal(await evaluate(`document.querySelectorAll(${q(paper)}).length`), 1);
  await openTab();
  await choose('Dock intake cover');
  await checkPaper(coverTitle, true);
  await shot('docx-83-inserted-native-cover');
  await saveDocument();

  const first = readFileSync(path);
  const inserted = unzipSync(first);
  assert.deepEqual(inserted['word/glossary/document.xml'], baseline['word/glossary/document.xml']);
  assert.deepEqual(inserted['word/glossary/media/cover-mark.png'], baseline['word/glossary/media/cover-mark.png']);
  assert.match(Buffer.from(inserted['word/document.xml']).toString(), /<w:docPartGallery w:val="Cover Pages"\/>/u);
  assert.match(Buffer.from(inserted['word/_rels/document.xml.rels']).toString(), /Target="glossary\/media\/cover-mark\.png"/u);
  proof('docx-83-saved-native-cover.docx', first);
  await reopenSavedOffice(name, '.office-page');
  await checkPaper(coverTitle, true);
  await shot('docx-83-reopened-native-cover');

  await openTab('页面');
  await choose('Follow-up cover');
  await checkPaper(replacementTitle, false);
  assert.equal(await evaluate(`${ui(cover)}.innerText.includes(${q(coverTitle)})`), false);
  await saveDocument();
  const second = readFileSync(path);
  const revised = unzipSync(second);
  assert.doesNotMatch(Buffer.from(revised['word/_rels/document.xml.rels']).toString(), /Target="glossary\/media\/cover-mark\.png"/u);
  assert.deepEqual(revised['word/glossary/media/cover-mark.png'], baseline['word/glossary/media/cover-mark.png']);
  proof('docx-83-saved-replaced-cover.docx', second);
  await reopenSavedOffice(name, '.office-page');
  await checkPaper(replacementTitle, false);
  await shot('docx-83-reopened-replaced-cover');
  await openTab('页面');
  const absent=()=>evaluate('!document.querySelector(".document-body").innerText.includes('+q(replacementTitle)+') && document.querySelector(".office-page").innerText.includes('+q(bodyTitle)+')');
  await hit('Remove the native cover','.document-ribbon button[aria-label="删除封面"]:enabled');
  await until(absent,'Cover removed and body restored on first page');
  await hit('Undo cover removal','.document-ribbon button[aria-label="撤销"]:enabled');
  await checkPaper(replacementTitle,false);
  await hit('Redo cover removal','.document-ribbon button[aria-label="重做"]:enabled');
  await until(absent,'Redo removes only cover');
  await saveDocument();
  await reopenSavedOffice(name,'.office-page');
  await until(absent,'Cover remains absent after reopening');
  await shot('docx-83-removed-cover');
  await toggleMax(false);
  passed('DOCX-E146');
}
