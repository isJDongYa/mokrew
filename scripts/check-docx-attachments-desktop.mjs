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
import { attachmentDocument, attachmentName, attachmentFixtures, fallbackImage, assertPackageAttachment, assertUpdatedFallback } from './docx-attachment-cases.mjs';

export { attachmentFixtures };

export async function checkDocxAttachments({ mouseClick, call, openOffice, reopenSavedOffice, saveDocument, activeDocument, host,
  evaluate, until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, ui }) {
  const paper = '.document-body .office-page';
  const ribbon = '.document-ribbon:not([hidden])';
  const picker = '.path-picker[open]';
  const projectFile = name => readFileSync(join(project, name));
  const original = projectFile(attachmentDocument);
  const q = JSON.stringify;
  const present = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const control = label => ribbon + ' button[aria-label=' + q(label) + ']:not(:disabled)';
  const sourceObject = '[data-word-embedded-object="archive-capsule-preview"]';
  const attached = paper + ' .word-embedded-object img[alt=' + q(attachmentName) + ']';
  const regularPicture = paper + ' img:not(.word-embedded-object img)';
  const naturalSize = selector => evaluate('(() => { const image = ' + ui(selector)
    + '; return image ? [image.naturalWidth, image.naturalHeight] : null; })()');
  const imagePainted = (selector, width, height) => until(() => evaluate('(() => { const image = ' + ui(selector)
    + '; return image?.naturalWidth === ' + width + ' && image.naturalHeight === ' + height
    + ' && image.getBoundingClientRect().width > 110 && image.getBoundingClientRect().height > 25; })()'),
    'The local object image paints at expected dimensions ' + width + ' × ' + height);
  const pick = async name => {
    const address = picker + ' .path-picker-toolbar input';
    const idle = picker + ' .path-picker-list[aria-busy="false"]';
    await present(address, 'Open Word file picker');
    await present(idle, 'Current file picker folder loads');
    if (await evaluate(ui(address) + '.value') !== project) {
      await evaluate('(() => { const address = ' + ui(address) + '; address.value = ' + q(project) + '; address.form.requestSubmit(); })()');
    }
    const row = idle + ' .path-picker-row[data-path=' + q(join(project, name)) + ']';
    await hit('Select the file ' + name, row);
    await present(row + '[aria-selected="true"]', 'The expected file is selected');
    await hit('Confirm the selected file', picker + ' .path-picker-accept:not(:disabled)');
    await until(() => evaluate('!' + ui(picker)), 'mokrew completes the native file operation');
  };
  const currentObjects = async () => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument() });
    return content.word.blocks.filter(block => block.drawingKind === 'embedded-object');
  };

  await resize(1620, 1020);
  await openOffice(attachmentDocument, paper);
  await until(() => evaluate(ui(paper) + '?.innerText.includes("Reservoir Meter Attachment Return")'), 'Authored reservoir record is visible');
  const existingImage = sourceObject + ' img';
  await until(async () => (await naturalSize(existingImage))?.[0] > 0, 'Original OLE object fallback is rendered');
  await until(async () => (await naturalSize(regularPicture))?.[0] > 0, 'Ordinary drawing sharing the relationship is rendered');
  const originalPicture = await naturalSize(regularPicture);
  assert.deepEqual(await naturalSize(existingImage), originalPicture);
  await hit('Enter Word edit mode', 'button.document-mode[aria-label="编辑"]');
  await hit('Open native Insert ribbon', '[role=tab][aria-label="插入"]');
  await hit('Insert generic document attachment', control('插入附件'));
  await pick(attachmentName);
  await imagePainted(attached, 420, 68);
  const embedded = (await currentObjects()).find(object => object.attachmentName === attachmentName);
  assert.ok(embedded?.partPath.startsWith('word/embeddings/'));
  assert.equal(embedded.programId, 'Package');
  assert.equal(embedded.drawAspect, 'icon');
  await shot('docx-87-native-file-attachment');

  await mouseClick(control('查找命令'));
  await present('.office-command-search input','command search ready');
  await call('Input.insertText',{text:'替换对象后备图'});
  await mouseClick('.office-command-result[aria-label="替换对象后备图"]');
  await hit('Select the original Word object', '[role=menuitem][aria-label="Archive capsule verification scan"]');
  await pick(fallbackImage);
  await imagePainted(existingImage, 660, 240);
  assert.deepEqual(await naturalSize(regularPicture), originalPicture);
  await saveDocument();
  const saved = projectFile(attachmentDocument);
  const embeddedPart = assertPackageAttachment(saved, projectFile(attachmentName));
  assertUpdatedFallback(saved, original, projectFile(fallbackImage));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-87-attachment-and-fallback-saved.docx'), saved);
  }

  await reopenSavedOffice(attachmentDocument, paper);
  await imagePainted(attached, 420, 68);
  await imagePainted(existingImage, 660, 240);
  assert.deepEqual(await naturalSize(regularPicture), originalPicture);
  assert.equal((await currentObjects()).find(item => item.attachmentName === attachmentName).partPath, embeddedPart);
  await shot('docx-87-reopened-object-and-attachment');
  await toggleMax(false);
  passed('DOCX-E193', 'DOCX-E194');
}
