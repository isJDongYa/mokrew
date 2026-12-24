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
import { readFileSync } from 'node:fs';
import { basename, join } from 'node:path';

const fixture = 'arlington-v002-external-xref/pdf-1.7';
export const pdfExternalXrefFixtures = [`${fixture}/reference-external.pdf`, `${fixture}/offset-table.bin`];

export async function checkPdfExternalXrefDesktop({ activeDocument, evaluate, hit, host, project, shot, ui, until }) {
  const document = basename(pdfExternalXrefFixtures[0]);
  const companion = basename(pdfExternalXrefFixtures[1]);
  const picker = '.path-picker[open]';
  const titleButton = `button.title[aria-label=${JSON.stringify(document)}]`;
  const title = `.tab ${titleButton}`;
  const active = `.tab[data-active=true] ${titleButton}`;
  const pdfPage = '.document-pane .pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const file = `.file-row[aria-label=${JSON.stringify(document)}]`;
  const shown = selector => evaluate(`Boolean(${ui(selector)})`);

  async function requestCompanion() {
    await hit('open the PDF from its workspace file row', file);
    await until(async () => (await evaluate(`${ui(picker + ' .path-picker-title')}?.textContent`))?.includes(companion),
      'the PDF names its required companion in the existing path picker');
  }

  async function choose(name) {
    const row = `${picker} .path-picker-row[data-path=${JSON.stringify(join(project, name))}]`;
    const visible = await shown(row);
    if (!visible) {
      await evaluate(`(() => {
        const address = ${ui(picker + ' .path-picker-toolbar input')};
        address.value = ${JSON.stringify(project)};
        address.form.requestSubmit();
      })()`);
    }
    await hit(`select the workspace file ${name}`, row);
    await hit('confirm the explicit companion selection', picker + ' .path-picker-accept:not([disabled])');
  }

  await requestCompanion();
  await choose('brief.txt');
  await until(async () => {
    const message = await evaluate(`${ui(picker + ' .path-picker-error:not([hidden])')}?.textContent`);
    return message?.includes(companion) && message.includes('大小写');
  }, 'a wrong companion name is rejected before opening the PDF');
  assert.equal(await shown(title), false);
  await hit('cancel the companion picker', picker + ' button[aria-label="取消"]');
  await until(async () => !(await shown(picker)), 'cancelling the picker leaves the PDF unopened');
  assert.equal(await shown(title), false);

  await requestCompanion();
  await choose(companion);
  await until(async () => await shown(active) && await shown(pdfPage), 'the selected companion unlocks the rendered PDF page');
  await shot('pdf-external-xref-opened');
  const original = readFileSync(join(project, document));
  const id = await activeDocument();
  await hit('switch the opened PDF to edit mode', 'button.document-mode[aria-label="编辑"]');
  await until(() => shown('.document-ribbon:not([hidden])'), 'enter native PDF edit mode');
  const revisedTitle = 'Historical offset table verified in desktop';
  await host.runtime.dispatch('document.command', { id,
    command: { kind: 'pdf.setMetadata', values: { Title: revisedTitle } } });
  await host.runtime.dispatch('document.save', { id });
  const saved = readFileSync(join(project, document));
  assert.ok(saved.length > original.length);
  assert.deepEqual(saved.subarray(0, original.length), original);
  assert.ok(saved.subarray(original.length).includes(Buffer.from(revisedTitle)));
  await hit('close the saved PDF tab', title + ' ~ .tab-close');
  await until(async () => !(await shown(title)), 'the first PDF tab has closed');
  await host.runtime.dispatch('document.discard', { id });

  await requestCompanion();
  await choose(companion);
  await until(async () => await shown(active) && await shown(pdfPage), 'the saved PDF opens with the expressly selected companion');
  assert.notEqual(await activeDocument(), id);
  assert.deepEqual(readFileSync(join(project, document)), saved);
  await shot('pdf-external-xref-reopened');
  console.log('PDF external cross-reference companion selection, cancellation, native saving and reopening verified');
}
