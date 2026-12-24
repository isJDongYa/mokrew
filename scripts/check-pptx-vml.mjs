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
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-vml');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const fixture = join(fixtures, 'pptx-63-legacy-vml-static-control.pptx');
const original = readFileSync(fixture);
const open = bytes => createPptxDocumentSession(fixture, bytes);
const parts = ['ppt/drawings/legacyIndicator1.vml', 'ppt/drawings/_rels/legacyIndicator1.vml.rels',
  'ppt/activeX/legacyIndicator1.xml', 'ppt/media/legacyIndicator.png', 'ppt/slides/_rels/slide1.xml.rels'];
const expected = { x: 1295400, y: 1905000, width: 2286000, height: 793750 };

function checkLegacy(session) {
  const result = session.ast().presentation.slides[0].legacy;
  assert.equal(result.drawings[0].partPath, parts[0]);
  const [first, hidden] = result.drawings[0].shapes;
  assert.deepEqual(first.bounds, expected);
  assert.equal(first.shapeId, '_x0000_s1026');
  assert.equal(first.image.partPath, parts[3]);
  assert.deepEqual(first.image.pixels, { width: 160, height: 80 });
  assert.deepEqual(first.image.naturalSize, { width: 1524000, height: 762000 });
  assert.deepEqual(hidden.bounds, { x: 5334000, y: 4286250, width: 1143000, height: 381000 });
  assert.equal(hidden.hidden, true);
  assert.equal(result.controls[0].persistence.classId, '{01234567-89AB-4CDE-8123-456789ABCDEF}');
  assert.equal(result.controls[0].persistence.persistence, 'persistPropertyBag');
  assert.deepEqual(result.controls[0].persistence.properties, [
    { name: 'Caption', value: 'Intake status readout' }, { name: 'ForeColor', value: '65280' }, { name: 'Status', value: 'Ready & sealed' },
  ]);
  assert.equal(result.controls[0].persistence.partPath, parts[2]);
  assert.equal(result.preview.length, 1);
  assert.deepEqual(result.preview[0].bounds, expected);
  assert.equal(result.preview[0].type, 'image');
  assert.equal(result.preview[0].legacyVml, true);
}

test('PPTX-P112 PPTX-P113 PPTX-P196 PPTX-P197 read and preserve the legacy VML geometry, image size and control property bag', () => {
  const session = open(original);
  let saved;
  try {
    checkLegacy(session);
    const result = session.apply({ kind: 'presentation.replaceText', search: 'Legacy intake panel', replacement: 'Reviewed intake panel' });
    assert.equal(result.changed, true);
    saved = session.serialize();
  } finally { session.close(); }

  const before = unzipSync(original), after = unzipSync(saved);
  for (const part of parts) assert.deepEqual(after[part], before[part], part);
  assert.match(Buffer.from(after['ppt/slides/slide1.xml']).toString(), /<p:control[^>]*spid="_x0000_s1026"/u);
  const reopened = open(saved);
  try {
    checkLegacy(reopened);
    assert.ok(reopened.ast().presentation.slides[0].elements.some(shape => shape.text === 'Reviewed intake panel'));
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-63-legacy-vml-native-reopened.pptx'), saved);
});
