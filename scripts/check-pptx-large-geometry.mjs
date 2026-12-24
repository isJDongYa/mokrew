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
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const runtime = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-large-geometry');
const { createPptxDocumentSession } = await import(pathToFileURL(join(runtime,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const fixture = 'pptx-70-large-composite-geometry.pptx';
const target = 'ppt/slides/composite160.xml';

test('PPTX-V021 reports one source-located geometry violation in a 160-page composite and repairs it using the native AST', async () => {
  const bytes = readFileSync(join(fixtures, fixture));
  const opened = createPptxDocumentSession(fixture, bytes);
  try {
    const draft = opened.ast().presentation;
    assert.deepEqual(draft.slideSize, { width: 51_206_400, height: 28_803_600 });
    assert.equal(draft.slides.length, 160);
    assert.ok(draft.slides.some(page => page.elements.some(item => item.type === 'diagram')));
    const last = draft.slides.at(-1);
    const marker = last.elements.find(item => item.id === '9001');
    assert.equal(marker.bounds.height, -1);
    const issue = await opened.validateSchema({});
    assert.deepEqual([issue.checkedParts, issue.invalidParts, issue.issueCount], [199, 1, 1]);
    const [invalid] = issue.issues;
    assert.equal(invalid.part, target);
    assert.ok(invalid.line > 0);
    assert.match(invalid.xpath, /\/p:spPr\/a:xfrm\/a:ext$/u);
    assert.match(invalid.detail, /attribute 'cy'.*minInclusive/u);
    assert.equal(opened.apply({ kind: 'presentation.setShapeTransform', slideId: last.id, shapeId: marker.id,
      bounds: { ...marker.bounds, height: 1_097_280 } }).changed, true);
    const written = opened.save();
    const decoded = unzipSync(written), original = unzipSync(bytes);
    assert.equal(Object.keys(decoded).length, 389);
    for (const part of Object.keys(original)) if (part !== target) assert.deepEqual(decoded[part], original[part], part);
    const reopened = createPptxDocumentSession(fixture, written);
    try {
      assert.equal(reopened.preview().presentation.slides.at(-1).elements.find(item => item.id === '9001').bounds.height, 1_097_280);
      const validation = await reopened.validateSchema({});
      assert.deepEqual([validation.checkedParts, validation.invalidParts, validation.issueCount], [199, 0, 0]);
    } finally { reopened.close(); }
    mkdirSync(artifacts, { recursive: true });
    writeFileSync(join(artifacts, 'comparison-70-composite-geometry-repaired.pptx'), written);
  } finally { opened.close(); }
});
