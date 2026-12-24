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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-vml-group-clip');
const packages = join(tree, 'node_modules/@mokrew');
const load = path => import(pathToFileURL(join(packages, path)).href);
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime/';
const { createPptxDocumentSession } = await load(runtime + 'session.js');
const { readVmlClipPaths } = await load(runtime + 'presentation/vmlClipPath.js');
const { validateOoxmlSchema } = await load('document/dist/opc/ooxml/schemaValidation.js');
const fixture = join(fixtures, 'pptx-84-explicit-vml-group-clip-and-drawingml-overflow.pptx');
const open = bytes => createPptxDocumentSession(fixture, bytes);
const slide = session => session.ast().presentation.slides[0];

const space = { x: 0, y: 0, width: 100, height: 100 };
test('decodes Office VML clip path sets, relative and omitted coordinates, curves, and ordered arc segments', () => {
  assert.deepEqual(readVmlClipPaths('m10,10 r,75 r65,0 r,-75 x e', space), ['M 0.1 0.1 L 0.1 0.85 L 0.75 0.85 L 0.75 0.1 Z']);
  assert.deepEqual(readVmlClipPaths('m0,50c0,25,25,0,50,0l100,0,100,100,0,100xe', space),
    ['M 0 0.5 C 0 0.25 0.25 0 0.5 0 L 1 0 L 1 1 L 0 1 Z']);
  assert.deepEqual(readVmlClipPaths('m0,100qb10,20,80,0,100,100xe', space), ['M 0 1 Q 0.1 0.2 0.45 0.1 Q 0.8 0 1 1 Z']);
  assert.deepEqual(readVmlClipPaths('wr0,0,100,100,100,50,0,50xe', space), ['M 1 0.5 A 0.5 0.5 0 0 1 0 0.5 Z']);
  assert.equal(readVmlClipPaths('m@0,@1l1,1xe', space), undefined, 'source formula reference does not paint as a guessed polygon');
});

test('PPTX-P139 preserves explicit Transitional VML group clips and regular DrawingML overflow through a native edit', () => {
  const original = readFileSync(fixture);
  const session = open(original);
  let saved, expected;
  try {
    const page = slide(session);
    const [preview] = page.legacy.preview;
    expected = preview.legacyVmlClips;
    assert.equal(expected.length, 2);
    assert.deepEqual(expected[0].coordinates, { x: 10, y: 20, width: 1000, height: 500 });
    assert.deepEqual(expected[0].outlines, ['M 0 0 L 0.5 0 L 0.5 1 L 0 1 Z']);
    assert.match(expected[1].outlines[0], /^M 0 0.4 C 0 0.152 /u);
    assert.deepEqual(expected[1].bounds, preview.bounds);
    const group = page.elements.find(shape => shape.id === '841');
    assert.ok(group.children[0].bounds.x + group.children[0].bounds.width > group.childBounds.width);
    assert.equal(group.legacyVmlClips, undefined);
    const title = page.elements.find(shape => shape.id === '2');
    assert.equal(session.apply({ kind: 'presentation.setShapeText', slideId: page.id, shapeId: title.id,
      paragraphs: [{ runs: [{ text: 'Verified legacy group clip', fontSize: 34, color: '#15364E' }] }] }).changed, true);
    saved = session.serialize();
  } finally { session.close(); }
  const before = unzipSync(original), after = unzipSync(saved);
  for (const [part, contents] of Object.entries(before)) {
    if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(after[part], contents, part);
  }
  const schema = validateOoxmlSchema(new Map(Object.entries(after)), [{ path: 'ppt/slides/slide1.xml', contentType: 'application/xml' }], 'transitional');
  assert.equal(schema.checkedParts, 1);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  const reopened = open(saved);
  try {
    assert.deepEqual(slide(reopened).legacy.preview[0].legacyVmlClips, expected);
    assert.equal(slide(reopened).elements.find(shape => shape.id === '2').text, 'Verified legacy group clip');
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-84-native-vml-group-clip-reopened.pptx'), saved);
});
