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

export const protectedCommandFixtures = ['docx-76-protected-inspection-form.docx'];

export async function checkDocxProtectedCommands(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, waitForForm, resize,
    project, savedChecklistSamples, toggleMax, ui, valueOf } = context;
  const [name] = protectedCommandFixtures;
  const selector = '.office-command-search input[type=search]';
  const filled = 'Hannah Li';
  const paper = '.document-body .office-page';
  await resize(1590, 1000);
  await openOffice(name, '.office-page');
  await hit('Enter protected form editing', 'button.document-mode[aria-label="编辑"]');
  await hit('Select the native protected-form Developer ribbon', '[role=tab][aria-label="开发工具"]');
  await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden]) button[aria-label="填写允许编辑的控件"]:not(:disabled)') + ')'),
    'The protected-form ribbon is mounted');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  await hit('Open the actual Word command palette', '.document-ribbon:not([hidden]) button[aria-label="查找命令"]');
  await until(() => evaluate('Boolean(' + ui(selector) + ')'), 'The office command palette opens');
  const search = value => evaluate(`(() => {
    const query = ${ui(selector)};
    query.value = ${JSON.stringify(value)};
    query.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await search('修改控件内容');
  assert.equal(await evaluate('document.querySelectorAll(".office-command-result").length'), 0, 'write commands unavailable to the protected form are absent');
  await search('填写');
  const allowed = '.office-command-result[aria-label="填写允许编辑的控件"]:not(:disabled)';
  await until(() => evaluate('Boolean(' + ui(allowed) + ')'), 'The actual command palette finds the permitted form operation');
  await shot('docx-76-find-permitted-form-command');
  await hit('Invoke the available command from the palette', allowed);
  const allowedControl = '[role=menuitem][aria-label="Shift operator"]';
  await until(() => evaluate('Boolean(' + ui(allowedControl) + ')'), 'The command lets an unlocked control be chosen');
  assert.equal(await evaluate('Boolean(' + ui('[role=menuitem][aria-label="Supervisory approval"]') + ')'), false);
  await hit('Select the unlocked control for filling', allowedControl);
  const field = '.form-popover [aria-label="Shift operator"]';
  await until(() => evaluate('Boolean(' + ui(field) + ')'), 'The value editor opens for the permitted control');
  await valueOf(field, filled);
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  const verifyPaint = () => until(() => evaluate(`${ui(paper)}.innerText.includes(${JSON.stringify('Shift operator: ' + filled)})
    && ${ui(paper)}.innerText.includes('Fixed review record')`), 'The rendered native form shows the authorized value and original locked content');
  await verifyPaint();
  await saveDocument();
  const bytes = readFileSync(join(project, name));
  const native = unzipSync(bytes);
  assert.match(Buffer.from(native['customXml/item76.xml']).toString(), /<fac:operator>Hannah Li<\/fac:operator>/u);
  assert.match(Buffer.from(native['word/settings.xml']).toString(), /w:documentProtection w:edit="forms" w:enforcement="1"/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-76-protected-palette-saved.docx'), bytes);
  }
  await reopenSavedOffice(name, '.office-page');
  await verifyPaint();
  await shot('docx-76-protected-palette-reopened');
  await toggleMax(false);
  passed('DOCX-E040');
}
