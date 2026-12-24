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
import { closeSync, copyFileSync, existsSync, openSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const reference = 'docx-86-empty-paper.docx';
export const blankDocxFixtures = [reference];

export async function checkDocxBlank({ reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, valueOf, toggleMax, resize, waitForForm, project, savedChecklistSamples, ui }) {
  const name = 'Blank intake handover.docx';
  const target = join(project, name);
  const panel = '.file-list[aria-label]';
  const surface = '.document-body .office-page';
  const paper = surface + ' .word-page-body';
  const openMenu = "document.querySelector(" + JSON.stringify(panel) + ")";
  await resize(1520, 950);
  assert.equal(existsSync(target), false);
  await until(() => evaluate('Boolean(' + openMenu + ')'), 'show the real Files pane');
  await evaluate(`(() => {
    const list = ${openMenu};
    const r = list.getBoundingClientRect();
    list.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: r.left + 20, clientY: r.top + 36, button: 2 }));
  })()`);
  await hit('find native New Word document in the Files menu', '[role=menuitem][aria-label="新建 Word 文档"]');
  const path = '.form-popover input';
  await until(() => evaluate('Boolean(' + ui(path) + ')'), 'ask for the actual blank Word path');
  await valueOf(path, 'Blank intake handover');
  await click('.form-popover form button[type=submit]');
  await until(() => existsSync(target), 'create, without replacing, the requested local Word file');
  await until(() => evaluate('Boolean(' + ui(surface) + ')'), 'display a genuine native blank Word page');
  assert.deepEqual(unzipSync(readFileSync(target)), unzipSync(readFileSync(join(project, reference))));
  assert.equal(await evaluate(ui(paper) + '?.innerText.trim() ?? ""'), '');
  const previous = readFileSync(target);
  const descriptor = openSync(target, 'r');
  const before = statSync(target);
  try {
    await toggleMax(true);
    await hit('edit the new blank Word document', 'button.document-mode[aria-label="编辑"]');
    await hit('open Word Insert ribbon', '[role=tab][aria-label="插入"]');
    await hit('insert first real native paragraph', '.document-ribbon button[aria-label="插入段落"]');
    await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'show the native text entry');
    await valueOf('.form-popover textarea', 'First verified page in the new DOCX.');
    await click('.form-popover form button[type=submit]');
    await waitForForm();
    await saveDocument();
    if (process.platform !== 'win32') {
      assert.notEqual(statSync(target).ino, before.ino, 'verified native save atomically replaced the original filesystem entry');
      assert.deepEqual(readFileSync(descriptor), previous, 'already open reader still observes the entire original DOCX');
    }
    const current = unzipSync(readFileSync(target));
    assert.match(Buffer.from(current['word/document.xml']).toString(), /First verified page in the new DOCX\./u);
  } finally { closeSync(descriptor) }
  await reopenSavedOffice(name, surface);
  await until(() => evaluate(ui(surface) + '?.innerText.includes("First verified page in the new DOCX.")'), 'actually paint the saved first page from disk');
  await shot('docx-42-new-word-document-reopened');
  if (savedChecklistSamples) copyFileSync(target, join(savedChecklistSamples, 'docx-86-word-document-reopened.docx'));
  passed('DOCX-E030');
  if (process.platform !== 'win32') passed('DOCX-E029');
  await toggleMax(false);
  await resize(1280, 900);
}
