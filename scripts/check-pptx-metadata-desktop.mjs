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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-41-sync-and-programmable-tags.pptx';
export const pptxMetadataFixtures = [name];

export async function checkPptxMetadataDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, hit,
    ui, resize, shot, waitForForm, project, savedChecklistSamples, host, passed } = context;
  const file = join(project, name);
  const original = unzipSync(readFileSync(file));
  const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const heading = page + ' .slide-shape[data-slide-text-object="slide:2"]';
  const rendered = text => until(() => evaluate(`${ui(heading)}?.textContent.trim() === ${JSON.stringify(text)}`), 'rendered title ' + text);
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  function declared(presentation) {
    return {
      document: presentation.attachedMetadata, slide: presentation.slides[0].attachedMetadata,
      publishing: presentation.htmlPublication, properties: presentation.package.propertyParts,
    };
  }
  await resize(1536, 968);
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  await rendered('Maintenance window');
  const metadata = declared(await read());
  assert.equal(metadata.slide.slideSync.server.target, 'https://planning.example.invalid/library/templates.pptx');
  assert.equal(metadata.publishing.location.target, 'https://planning.example.invalid/pub/harbor.html');
  assert.equal(metadata.document.tags[0].items[1].value, 'field-lab');
  assert.equal(metadata.properties.custom, 'docProps/custom.xml');
  await hit('enter native presentation editing', 'button.document-mode[aria-label="编辑"]');
  await hit('open text commands', '[role=tab][aria-label="开始"]');
  await hit('edit the text through the native find and replace', 'button[aria-label="替换文字"]');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const [search, replacement] = form.querySelectorAll('input');
    search.value = 'Maintenance window';
    replacement.value = 'Reviewed maintenance';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await rendered('Reviewed maintenance');
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  for (const part of Object.keys(original)) {
    if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(saved[part], original[part], part);
  }
  await reopenSavedOffice(name, '.slide-surface[data-document-page="1"]');
  await rendered('Reviewed maintenance');
  assert.deepEqual(declared(await read()), metadata);
  await shot('checklist-pptx-41-native-metadata-preserved');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-41-native-metadata-desktop-reopened.pptx'));
  }
  passed('PPTX-E353');
}
