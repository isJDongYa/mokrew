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
import { buildId, documentSamples, installed } from '../../document-check.mjs';

export function decks(name) {
  const { output, sample } = documentSamples('pptx', name);
  return { build: buildId(), read: sample, output };
}

export const session = () => installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');

export async function textFitDeck(suite) {
  const { build, output, read } = decks(suite);
  const name = 'arch07-input-b0d15b5a6861.pptx';
  const target = {
    product: 'desktop-slides', platform: 'macos', version: '12.1.29182',
    language: 'zh-CN', fonts: 'Courier New', purpose: 'display'
  };
  const { create } = await installed('growth.document.pptx/dist/format.js');
  return { name, build, target, output, create, read: () => read(name) };
}

export function assertSlideCompilation(doc, archiveMode, part) {
  const compiled = doc.lastCompilation();
  assert.equal(compiled.revision, doc.state().revision);
  assert.equal(compiled.archiveMode, archiveMode);
  assert.deepEqual(compiled.changedParts, [part]);
}
