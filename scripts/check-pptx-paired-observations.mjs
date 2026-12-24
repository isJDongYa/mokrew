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
// Compare immutable presentation pairs. The independent reader also covers
// files with broken links which the application must reject before editing.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId, documentSamples } from './document-check.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass the external pair directory with manifest.json, four reports and digest-named controls');
const directory = resolve(process.argv[2]);
const { fixtures, sample, output } = documentSamples('pptx', 'paired-observations');
const observations = join(output, 'observations.json');
verifyParts('paired-observations', [directory, fixtures, observations], { schemas: false });
const { controls, records } = JSON.parse(readFileSync(observations));
const { createPptxDocumentSession: open } = await session();
const raw = readFileSync(join(directory, 'manifest.json'));
assert.equal(sha256(raw), controls.manifest);
const cases = JSON.parse(raw);
assert.deepEqual(Object.keys(records).sort(), Object.keys(cases).sort());

function rejection(code, diagnostic) {
  const { location } = diagnostic;
  assert.equal(diagnostic.code, 'broken-relationship');
  if (code === 'P115') {
    assert.equal(diagnostic.missingTargetCount, 52);
    assert.deepEqual(location, { partPath: 'ppt/slides/_rels/slide103.xml.rels',
      relationshipId: 'rId5', target: '../diagrams/drawing35.xml' });
  } else if (code === 'P124') {
    assert.deepEqual(location, { partPath: 'ppt/charts/_rels/chartEx1.xml.rels', relationshipId: 'rId1' });
    assert.match(diagnostic.message, /external Target missing or empty/);
  } else {
    assert.ok(['P099', 'P144'].includes(code));
    assert.deepEqual(diagnostic.missingCommentReferences, [
      { partPath: 'ppt/slides/slide1.xml', relationshipId: 'rId5' },
      { partPath: 'ppt/slides/slide2.xml', relationshipId: 'rId4' },
    ]);
  }
}

const outcomes = [];
for (const [code, pair] of Object.entries(cases)) {
  test(code + ' control pair retains the recorded page IDs and visibility or a known rejection', () => {
    const { fixture } = records[code];
    for (const side of ['source', 'result']) {
      const resaved = side === 'result';
      const expected = pair[side];
      const path = resaved ? join(directory, expected.sha256 + '.pptx') : join(fixtures, fixture);
      const input = resaved ? readFileSync(path) : sample(fixture);
      assert.equal(sha256(input), expected.sha256);
      const record = { code, side, sha256: expected.sha256 };
      if (resaved && ['P099', 'P115', 'P124', 'P144'].includes(code)) {
        assert.throws(() => open(path, input), error => {
          assert.equal(error.name, 'PptxParseError');
          rejection(code, error.diagnostic);
          record.rejected = error.diagnostic;
          return true;
        });
      } else {
        const doc = open(path, input);
        try {
          const { slides } = doc.ast().presentation;
          assert.deepEqual(slides.map(item => [item.id, !item.hidden]), expected.slides.map(item => [item.id, item.show]));
          assert.equal(doc.state().dirty, false);
          assert.equal(sha256(doc.serialize()), record.sha256);
          record.pages = slides.length;
        } finally { doc.close(); }
      }
      assert.equal(sha256(readFileSync(path)), record.sha256);
      outcomes.push(record);
    }
  });
}

test('All 94 source documents and 94 controls accounted for', () => {
  assert.equal(outcomes.length, 188);
  assert.equal(outcomes.filter(row => row.rejected).length, 4);
  for (const [name, hash] of Object.entries(controls)) {
    const file = name === 'manifest' ? 'manifest.json' : name + '.json.gz';
    assert.equal(sha256(readFileSync(join(directory, file))), hash);
  }
  writeFileSync(join(output, 'native.json'), JSON.stringify({ build: buildId(), outcomes }, null, 2) + '\n');
});
