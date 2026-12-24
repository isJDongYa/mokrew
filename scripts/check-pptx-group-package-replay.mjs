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
// Verify the closed packages and retained image regions of the archived P047 edits.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { test } from 'node:test';
import { gunzipSync } from 'node:zlib';
import { unzipSync } from 'fflate';
import { buildId, documentSamples } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { nativeHandoffFixtures } from './pptx-handoff-fixtures.mjs';
import { open } from './pptx-checks/support/declaration-imports.mjs';
import { checkGroupRegions } from './pptx-checks/support/group-replay-regions.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const inputs = process.argv.slice(2).map(file => resolve(file));
assert.equal(inputs.length, 5, 'Pass the stage ZIP, package report, Agent archive, comparison archive and capture index');
const { output, fixtures, sample } = documentSamples('pptx', 'group-package-replay');
const files = inputs.map(path => readFileSync(path));
const hashes = files.map(sha256);
assert.equal(hashes[1], '37dc9fffa19ba422465145fa66fb83bee304ea8a637342ce3ec552b3a121d687');
assert.equal(hashes[4], '2fda93a0b418d23317b4b0dacab1307c74e95824b17d4fef6f9968f4f823b4c8');
const source = sample(nativeHandoffFixtures.P047);
verifyParts('group-replay-parts', [...inputs, join(fixtures, nativeHandoffFixtures.P047), output], { schemas: false });
const saved = JSON.parse(readFileSync(join(output, 'independent.json'), 'utf8'));
const packages = new Map([[sha256(source), source]]);
const control = saved.control.output;
packages.set(control, Buffer.from(JSON.parse(gunzipSync(files[3])).pptxBySHA256[control], 'base64'));
const expected = new Set(saved.routes.flat().map(step => step.output));
for (const data of Object.values(unzipSync(files[0]))) {
  const hash = sha256(data);
  if (expected.has(hash)) packages.set(hash, data);
}
assert.deepEqual(new Set(packages.keys()), new Set(Object.keys(saved.states)));
assert.equal(packages.size, 13);

function inspectShapes(state, key, shapes) {
  assert.deepEqual(shapes.map(item => item.id), state.order[key]);
  let total = 0;
  for (const shape of shapes) {
    const id = key + '/' + shape.id;
    const item = state.objects[id];
    const { off, size, rotation, flip } = item.local;
    assert.equal(shape.type, item.kind === 'grpSp' ? 'group' : 'shape');
    assert.equal(shape.name, item.name);
    assert.deepEqual(shape.bounds, { x: off[0], y: off[1], width: size[0], height: size[1] });
    assert.equal(shape.rotation, rotation);
    assert.deepEqual([!!shape.flipHorizontal, !!shape.flipVertical], flip);
    if (shape.type === 'group') total += inspectShapes(state, id, shape.children);
    else {
      assert.equal(shape.text ?? '', item.text.join(''));
      assert.equal(shape.geometry.preset, item.geometry);
    }
    total++;
  }
  return total;
}

const rows = [];
for (const [hash, bytes] of packages) {
  test('P047 closed group package ' + hash.slice(0, 12), () => {
    const state = saved.states[hash];
    assert.equal(sha256(bytes), state.sha);
    const session = open(hash + '.pptx', bytes);
    try {
      const { slides } = session.ast().presentation;
      assert.equal(slides.length, 3);
      let shapes = 0;
      for (const [i, page] of slides.entries()) {
        const ref = state.pages[i];
        assert.equal(page.id, ref.id);
        assert.equal(page.partPath, ref.part);
        assert.equal(!page.hidden, ref.show);
        assert.equal(page.layout.partPath, ref.layout);
        assert.equal(page.master.partPath, ref.master);
        assert.equal(page.notes.partPath, ref.notes);
        shapes += inspectShapes(state, page.id, page.elements);
      }
      assert.equal(shapes, 21);
      assert.equal(session.state().dirty, false);
      assert.equal(sha256(session.serialize()), hash);
      rows.push({ hash, shapes, edges: state.edges.length, payloads: state.payloads });
    } finally { session.close() }
  });
}
let captures;
test('P047 archived edits and retained image regions', async () => {
  captures = await checkGroupRegions(dirname(inputs[4]), JSON.parse(gunzipSync(files[4])));
});

test('P047 all stage inputs and archive bytes retain their identities', () => {
  assert.equal(rows.length, 13);
  assert.ok(captures);
  assert.deepEqual(inputs.map(path => sha256(readFileSync(path))), hashes);
  assert.deepEqual(sample(nativeHandoffFixtures.P047), source);
  writeFileSync(join(output, 'summary.json'), JSON.stringify({
    build: buildId(), inputs: hashes, original: sha256(source), routes: saved.routes.length, peers: saved.peers, captures, rows
  }, null, 2) + '\n');
});
