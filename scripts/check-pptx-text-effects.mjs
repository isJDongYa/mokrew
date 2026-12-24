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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-text-effects');
const packages = join(tree, 'node_modules/@mokrew');
const { createPptxDocumentSession } = await import(pathToFileURL(join(packages,
  'growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { validateOoxmlSchema } = await import(pathToFileURL(join(packages,
  'document/dist/opc/ooxml/schemaValidation.js')).href);
const fixture = join(fixtures, 'pptx-77-native-character-effects-and-3d.pptx');
const open = bytes => createPptxDocumentSession(fixture, bytes);
const shape = (session, number) => session.ast().presentation.slides[number - 1].elements[0];
const source = shape => shape.textBody.properties;
const ink = shape => shape.textBody.paragraphs[0].runs[0].textEffects;

function mutate(session, number, operation) {
  const slide = session.ast().presentation.slides[number - 1];
  const payload = { slideId: slide.id, shapeId: slide.elements[0].id };
  assert.equal(session.apply({ ...payload, ...operation }).changed, true);
}
const shadow = { radius: .5, distance: 19, direction: 8, color: '#932F78', opacity: 100 };
const glow = { radius: 13, color: '#DE7B19', opacity: 95 };
const reflection = { radius: 1, distance: 5, extent: 85, opacity: 84 };
const format = { depth: 33, contour: 1.2, material: 'plastic', extrusionColor: '#B15B2C', contourColor: '#17283D',
  topBevel: { preset: 'angle', width: 3, height: 4 }, bottomBevel: { preset: 'circle', width: 2, height: 2 } };
const rotation = { camera: 'perspectiveFront', x: -24, y: 38, z: 11, fieldOfView: 55 };

test('PPTX-E151–155 save native character effects and DrawingML text camera and extrusion', () => {
  const initial = open(readFileSync(fixture));
  let bytes;
  try {
    for (const [page, kind, settings] of [[1, 'outerShdw', shadow], [2, 'glow', glow], [3, 'reflection', reflection]]) {
      mutate(initial, page, { kind: 'presentation.formatTextRange', style: { textEffect: { kind, settings } } });
    }
    mutate(initial, 4, { kind: 'presentation.setTextBoxProperties', properties: { textFormat3d: format } });
    mutate(initial, 5, { kind: 'presentation.setTextBoxProperties', properties: { textRotation3d: rotation } });
    bytes = initial.serialize();
  } finally { initial.close(); }
  const files = unzipSync(bytes);
  const names = [1,2,3,4,5].map(number => 'ppt/slides/slide' + number + '.xml');
  const schema = validateOoxmlSchema(new Map(Object.entries(files)), names.map(path => ({ path, contentType: 'application/xml' })), 'transitional');
  assert.equal(schema.checkedParts, 5);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  const xml = names.map(name => Buffer.from(files[name]).toString());
  assert.match(xml[0], /<a:outerShdw[^>]*dist="241300"/u);
  assert.match(xml[1], /<a:glow[^>]*rad="165100"/u);
  assert.match(xml[2], /<a:reflection[^>]*sy="-100000"/u);
  assert.match(xml[3], /<a:sp3d[^>]*extrusionH="419100"/u);
  assert.match(xml[4], /<a:rot[^>]*lat="20160000"[^>]*lon="2280000"[^>]*rev="660000"/u);
  const reopened = open(bytes);
  try {
    assert.deepEqual(ink(shape(reopened, 1)), [{ type: 'outerShdw', radius: .5, distance: 19, direction: 8, color: '#932F78', transparency: 0 }]);
    assert.equal(ink(shape(reopened, 2))[0].radius, 13);
    assert.equal(ink(shape(reopened, 3))[0].scaleY, -100);
    assert.equal(ink(shape(reopened, 3))[0].endPosition, 85);
    assert.deepEqual(source(shape(reopened, 4)).textFormat3d, format);
    assert.equal(source(shape(reopened, 4)).textRotation3d.y, 36);
    assert.deepEqual(source(shape(reopened, 5)).textRotation3d, rotation);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-77-native-character-effects-reopened.pptx'), bytes);
});
