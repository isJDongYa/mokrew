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
import { copyFileSync, existsSync, mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';

export const wordVoiceOverFixtures = ['docx-29-gate-signal-handoff-accessible-order.docx'];

export async function checkDocxVoiceOver({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot,
  hit, click, valueOf, waitForForm, project, desktopPid, ui }) {
  const directory = resolve(process.env.MOKREW_VOICEOVER_SIGNAL_DIR);
  const [name] = wordVoiceOverFixtures;
  const page = '.office-page[data-document-page="2"]';
  assert.equal(process.platform, 'darwin');
  assert.ok(Number.isSafeInteger(desktopPid));
  mkdirSync(directory, { recursive: true });
  assert.equal(existsSync(join(directory, 'done')), false, 'Use a new directory for each actual VoiceOver observation.');
  await openOffice(name, page);
  await hit('open the accessibility sample in the native Word editor', 'button.document-mode[aria-label="编辑"]');
  await hit('select Word Insert', '[role=tab][aria-label="插入"]');
  await hit('insert a fresh native witness paragraph', '.document-ribbon button[aria-label="插入段落"]');
  await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'show the native paragraph entry');
  await valueOf('.form-popover textarea', 'Accessible Word handoff verification.');
  await click('.form-popover form button[type=submit]');
  await waitForForm();
  await saveDocument();
  copyFileSync(join(project, name), join(directory, 'docx-29-native-saved.docx'));
  await reopenSavedOffice(name, page);
  const body = ui('.document-body[role="document"]');
  await until(() => evaluate(`${body}.innerText.includes('Accessible Word handoff verification.')`), 'the actual reopened Word content renders');
  await evaluate(`${body}.focus()`);
  await shot('docx-46-native-document-for-voiceover');
  writeFileSync(join(directory, 'ready'), JSON.stringify({ pid: desktopPid, sample: name }) + '\n');
  await until(() => existsSync(join(directory, 'done')), 'the separate macOS VoiceOver observation', 1500000);
}
