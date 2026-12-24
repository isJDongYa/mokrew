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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { installed } from '../document-check.mjs';
import { verifyParts } from './support/verify-parts.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { rejectEdit, writeCopy } from './support/native-edits.mjs';

const { read: sample, output, build } = decks('preset-catalog');
const { createPptxDocumentSession } = await runtime();
const { pptxInsertableShapePresets: names } = await installed('pptx-shared/dist/pptx-drawing-presets.js');
const { resolveDrawingShapeGeometry } = await installed('document/dist/drawing/shape-geometry-core.js');
const filename = 'pptx-07-tables-and-charts.pptx';
const source = sample(filename);
const open = bytes => createPptxDocumentSession(filename, bytes);
assert.equal(names.length, 187);
assert.equal(new Set(names).size, 187);
const slide = deck => deck.ast().presentation.slides[0];
const shape = deck => slide(deck).elements.find(item => item.id === '9001');
const insert = (deck, preset) => ({ kind: 'presentation.addShape', slideId: slide(deck).id, shapeId: '9001',
  name: 'Preset', preset, text: 'P052', bounds: { x: 400000, y: 700000, width: 2200000, height: 1300000 } });
const xmlPart = 'ppt/slides/slide1.xml';
const base = open(source);
let triangle;
try {
  assert.equal(base.apply(insert(base, 'triangle')).changed, true);
  triangle = unzipSync(base.serialize());
} finally { base.close() }
const triangleXml = Buffer.from(triangle[xmlPart]).toString();
const marker = 'prst="triangle"';
assert.equal(triangleXml.split(marker).length, 2);
assert.ok(triangleXml.indexOf('id="9001"') < triangleXml.indexOf(marker));
const variant = preset => zipSync({ ...triangle, [xmlPart]: Buffer.from(triangleXml.replace(marker, 'prst="' + preset + '"')) }, { level: 1 });
function save(id, phase, { bytes, doc }) {
  const path = join(output, id + '-' + phase + '.pptx');
  if (doc) {
    bytes = writeCopy(doc, path, phase === 'created' ? 'full' : 'incremental', xmlPart);
  } else {
    writeFileSync(path, bytes);
    assert.deepEqual(readFileSync(path), Buffer.from(bytes));
  }
  const xml = unzipSync(bytes)[xmlPart];
  return { bytes, digest: { sha256: sha(bytes), slideSHA256: sha(xml) } };
}

function verify(deck, preset, hidden, known) {
  const item = shape(deck);
  assert.equal(item.text, 'P052');
  assert.equal(item.geometry.preset, preset);
  assert.equal(item.geometry.kind, 'preset');
  assert.equal(slide(deck).hidden, hidden);
  assert.equal(deck.ast().presentation.slides[0].partPath, xmlPart);
  if (known) {
    assert.ok(item.geometry.paths.length > 0);
    for (const path of item.geometry.paths) assert.ok(/^M /u.test(path.d) && !/NaN|Infinity/u.test(path.d));
  } else assert.equal(item.geometry.paths, undefined);
  return item.geometry;
}

function check(id, preset, known = true) {
  const imported = save(id, 'source', { bytes: variant(preset) });
  const doc = open(imported.bytes);
  let edited;
  try {
    const initial = verify(doc, preset, false, known);
    assert.equal(doc.apply({ kind: 'presentation.setSlideHidden', slideId: slide(doc).id, hidden: true }).changed, true);
    assert.deepEqual(verify(doc, preset, true, known), initial);
    assert.ok(doc.undo());
    verify(doc, preset, false, known);
    assert.ok(doc.redo());
    verify(doc, preset, true, known);
    edited = save(id, 'preserved', { doc });
  } finally { doc.close() }
  const cold = open(edited.bytes);
  try { verify(cold, preset, true, known) } finally { cold.close() }
  const fresh = open(source);
  let created, geometry;
  try {
    const command = insert(fresh, preset);
    if (!known) {
      rejectEdit(fresh, command, /insertable preset shape is unsupported/u);
      assert.equal(fresh.state().dirty, false);
      return { preset, source: imported.digest, preserved: edited.digest, rejectedCreation: true };
    }
    assert.equal(fresh.apply(command).changed, true);
    geometry = verify(fresh, preset, false, true);
    assert.ok(fresh.undo());
    assert.equal(shape(fresh), undefined);
    assert.equal(fresh.state().dirty, false);
    assert.ok(fresh.redo());
    assert.deepEqual(verify(fresh, preset, false, true), geometry);
    created = save(id, 'created', { doc: fresh });
  } finally { fresh.close() }
  const reopened = open(created.bytes);
  try { assert.deepEqual(verify(reopened, preset, false, true), geometry) } finally { reopened.close() }
  return { preset, source: imported.digest, preserved: edited.digest, created: created.digest,
    paths: geometry.paths.length, handles: geometry.handles.length, nativeHistory: true };
}

const results = { 'GE-04': check('GE-04', 'mokrewUnknown', false) };
for (const invalid of ['__proto__', 'constructor', 'UpArrow']) {
  assert.equal(resolveDrawingShapeGeometry({ kind: 'preset', preset: invalid, adjustments: [] }, 100, 50).paths, undefined);
}
for (const [index, preset] of names.entries()) {
  const id = 'GP-' + String(index + 1).padStart(3, '0');
  try { results[id] = check(id, preset) } catch (error) { console.error(id, preset); throw error }
  if ((index + 1) % 20 === 0) console.log(id, preset);
}
const report = { build, filename, sha256: sha(source), part: xmlPart, results };
writeFileSync(join(output, 'geometry.json'), JSON.stringify(report, null, 2));
verifyParts('preset-parts', [output]);
