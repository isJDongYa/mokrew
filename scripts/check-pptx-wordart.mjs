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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-wordart');
const packages = join(tree, 'node_modules/@mokrew');
const { createPptxDocumentSession } = await import(pathToFileURL(join(packages,
  'growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { validateOoxmlSchema } = await import(pathToFileURL(join(packages,
  'document/dist/opc/ooxml/schemaValidation.js')).href);
const { drawingTextWarpNames, drawingTextWarpPaths } = await import(pathToFileURL(join(packages,
  'document/dist/drawing/shapeGeometry.js')).href);
const fixture = join(fixtures, 'pptx-74-native-text-warp-and-wordart.pptx');
const original = readFileSync(fixture);
const open = data => createPptxDocumentSession(fixture, data);
const slide = (session, n) => session.ast().presentation.slides[n - 1];
const shape = (session, n) => slide(session, n).elements[0];
const warp = (session, n) => shape(session, n).textBody.properties.textWarp;

const checkPackage = (bytes, parts) => {
  const files = new Map(Object.entries(unzipSync(bytes)));
  const schema = validateOoxmlSchema(files, parts.map(path => ({ path, contentType: 'application/xml' })), 'transitional');
  assert.equal(schema.checkedParts, parts.length);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  return files;
};

const add = (session, command) => assert.equal(session.apply(command).changed, true);

test('PPTX-P168 reads both baseline and two-sided body geometries and their native adjustment formulas', () => {
  const session = open(original);
  try {
    assert.equal(shape(session, 1).textBody.properties.fromWordArt, true);
    assert.deepEqual(warp(session, 1), { preset: 'textArchUp', adjustments: [{ name: 'adj', formula: 'val 9300000' }] });
    assert.deepEqual(warp(session, 2), { preset: 'textWave1', adjustments: [
      { name: 'adj1', formula: 'val 18500' }, { name: 'adj2', formula: 'val 3500' },
    ] });
    assert.deepEqual(session.serialize(), original);
  } finally { session.close(); }
  assert.equal(drawingTextWarpNames.length, 41);
  for (const preset of drawingTextWarpNames.slice(1)) {
    const geometry = drawingTextWarpPaths(preset, [], 640, 190);
    assert.ok(geometry.every(path => /^M /u.test(path) && !/Infinity|NaN/u.test(path)) && geometry[0], preset);
  }
  assert.notDeepEqual(drawingTextWarpPaths('textArchUp', [], 640, 190),
    drawingTextWarpPaths('textArchUp', [{ name: 'adj', formula: 'val 9300000' }], 640, 190));
});

test('PPTX-E126/E146/E156 create editable WordArt and change native text color and preset', () => {
  const session = open(original);
  let bytes;
  try {
    add(session, { kind: 'presentation.formatTextRange', slideId: slide(session, 3).id, shapeId: shape(session, 3).id,
      style: { color: '#005F32' } });
    add(session, { kind: 'presentation.setTextBoxProperties', slideId: slide(session, 3).id, shapeId: shape(session, 3).id,
      properties: { textWarp: { preset: 'textInflate', adjustments: [{ name: 'adj', value: 25500 }] } } });
    add(session, { kind: 'presentation.addTextShape', slideId: slide(session, 4).id, shapeId: '744', name: 'WordArt',
      bounds: { x: 1350000, y: 1900000, width: 8210000, height: 2510000 },
      textWarp: { preset: 'textArchDown' }, paragraphs: [{ runs: [{ text: 'Measure the flow', color: '#AC2824', fontSize: 54 }] }],
    });
    add(session, { kind: 'presentation.setShapeText', slideId: slide(session, 4).id, shapeId: '744',
      paragraphs: [{ runs: [{ text: 'Measure the outlet flow', color: '#AC2824', fontSize: 54 }] }] });
    bytes = session.serialize();
  } finally { session.close(); }
  const files = checkPackage(bytes, ['ppt/slides/slide3.xml', 'ppt/slides/slide4.xml']);
  assert.match(Buffer.from(files.get('ppt/slides/slide3.xml')).toString(), /<a:prstTxWarp[^>]*prst="textInflate"/u);
  assert.match(Buffer.from(files.get('ppt/slides/slide3.xml')).toString(), /<a:gd name="adj" fmla="val 25500"/u);
  assert.match(Buffer.from(files.get('ppt/slides/slide4.xml')).toString(), /<a:bodyPr[^>]*fromWordArt="1"/u);
  assert.match(Buffer.from(files.get('ppt/slides/slide4.xml')).toString(), /<a:prstTxWarp[^>]*prst="textArchDown"/u);
  const reopened = open(bytes);
  try {
    assert.deepEqual(warp(reopened, 3), { preset: 'textInflate', adjustments: [{ name: 'adj', formula: 'val 25500' }] });
    assert.equal(shape(reopened, 3).textBody.paragraphs[0].runs[0].color, '#005F32');
    assert.equal(warp(reopened, 4).preset, 'textArchDown');
    assert.equal(shape(reopened, 4).text, 'Measure the outlet flow');
    assert.equal(shape(reopened, 4).textBody.paragraphs[0].runs[0].color, '#AC2824');
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-74-native-wordart-reopened.pptx'), bytes);
});
