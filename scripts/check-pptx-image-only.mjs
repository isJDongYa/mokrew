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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-image-only');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const fixture = 'pptx-69-image-only-shoreline-report.pptx';
const expected = ['East pier view', 'Harbour transfer view'];

test('PPTX-V019 retains two picture-only pages, exact media bytes, and a native slide fill across reopen', async () => {
  const original = readFileSync(join(fixtures, fixture));
  const session = createPptxDocumentSession(fixture, original);
  try {
    const before = session.preview().presentation;
    assert.deepEqual(before.slides.map(page => page.name), expected);
    assert.deepEqual(before.slides.map(page => page.elements.map(element => element.type)), [['image'], ['image']]);
    const sources = before.slides.map(page => page.elements[0].resourceId);
    assert.equal(new Set(sources).size, 2);
    const [first, second] = before.slides;
    const originalAssets = sources.map(resource => session.readPart(resource));
    assert.equal(session.apply({ kind: 'presentation.setSlideBackground', slideId: second.id, background: { color: '#D9EEE7' } }).changed, true);
    const saved = session.save();
    const parts = unzipSync(saved);
    for (const [path, value] of Object.entries(unzipSync(original))) if (path !== second.partPath) assert.deepEqual(parts[path], value, path);
    const reopened = createPptxDocumentSession(fixture, saved);
    try {
      const restored = reopened.preview().presentation.slides;
      assert.deepEqual(restored.map(page => page.id), [first.id, second.id]);
      assert.deepEqual(restored.map(page => page.elements.map(element => element.type)), [['image'], ['image']]);
      assert.deepEqual(restored.map(page => reopened.readPart(page.elements[0].resourceId)), originalAssets);
      assert.equal(restored[1].background.fill.color, '#D9EEE7');
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'comparison-69-image-only-native-edit-reopened.pptx'), saved);
  } finally { session.close(); }
});
