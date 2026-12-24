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
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { fieldProfile, fieldProfileFixtures, previousProfile, profileFields } from './docx-field-profile-cases.mjs';

export { fieldProfileFixtures };

export async function checkDocxFieldProfile({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
  toggleMax, resize, mouseClick, project, savedChecklistSamples, waitForForm, ui, call }) {
  const [name] = fieldProfileFixtures;
  const surface = '.office-page[data-document-page="1"]';
  const selector = '.document-body ' + surface + ' p[data-paragraph]';
  const command = name => 'button[aria-label=' + JSON.stringify(name) + ']:not(:disabled)';
  const oldSignature = 'Archived signature: Signed before reopening';
  const names = { USERNAME: 'Prepared by:', USERINITIALS: 'Approval initials:' };
  const form = ui('.form-popover form');

  async function painted(entries) {
    await until(() => evaluate('(() => { const lines = [...document.querySelectorAll(' + JSON.stringify(selector) + ')]'
      + '.map(line => line.innerText.trim()); return '
      + JSON.stringify(Object.entries(entries).map(([keyword, value]) => names[keyword] ? names[keyword] + ' ' + value : value))
      + '.every(line => lines.includes(line)) && lines.includes(' + JSON.stringify(oldSignature) + '); })()'),
    'the current native user fields render on the Word page');
  }
  async function openFields() {
    const edit='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean('+ui(edit)+')'))await hit('enter the native DOCX editor',edit);
    await hit('open field options from the references ribbon', '[role=tab][aria-label="引用"]');
    await clickWordRibbon({evaluate,mouseClick,until},command('字段用户信息'));
    await until(() => evaluate('Boolean(' + form + ')'), 'show Word field user information form');
  }

  await resize(1840, 1000);
  await openOffice(name, surface);
  await painted(previousProfile);
  await openFields();
  await evaluate('(() => { const form = ' + form + ';const values = ' + JSON.stringify([
    ['姓名', fieldProfile.name], ['姓名缩写', fieldProfile.initials], ['通信地址', fieldProfile.address],
  ]) + '; for (const [label, value] of values) form.querySelector("[aria-label=" + JSON.stringify(label) + "]").value = value;'
    + ' form.requestSubmit(); })()');
  await waitForForm();
  await hit('calculate all native fields from the current user information', command('更新所有正文域'));
  await painted(profileFields);
  await saveDocument();
  await reopenSavedOffice(name, surface);
  await painted(profileFields);
  const saved = join(project, name);
  const nativeParts = unzipSync(readFileSync(saved));
  const nativeWord = Buffer.from(nativeParts['word/document.xml']).toString();
  assert.match(nativeWord, /w:instr="USERNAME"[\s\S]{0,120}>梁敏<\/w:t>/u);
  assert.match(nativeWord, /w:instr="USERINITIALS"[\s\S]{0,120}>LM<\/w:t>/u);
  assert.match(nativeWord, /w:instr="USERADDRESS"[\s\S]{0,160}>47 Signal Walk<\/w:t><w:br\/><w:t[^>]*>North Intake Operations<\/w:t><w:br\/>/u);
  assert.match(Buffer.from(nativeParts['docProps/core.xml']).toString(), /Relay Station Archive/u);
  await shot('docx-word-field-user-profile-on-reopen');

  await openFields();
  for (const [label, expected] of [['姓名', fieldProfile.name], ['姓名缩写', fieldProfile.initials], ['通信地址', fieldProfile.address]]) {
    assert.equal(await evaluate(form + '.querySelector(' + JSON.stringify('[aria-label=' + JSON.stringify(label) + ']') + ')?.value'), expected);
  }
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await waitForForm();
  if (savedChecklistSamples) copyFileSync(saved, join(savedChecklistSamples, 'docx-57-field-user-profile-edited.docx'));
  passed('DOCX-V089', 'DOCX-V090', 'DOCX-V091');
  await toggleMax(false);
  await resize(1280, 900);
}
