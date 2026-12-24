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
// Strict, bidirectional comparisons of SHA-pinned originals and closed controls.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { after, test } from 'node:test';
import { gunzipSync, gzipSync } from 'node:zlib';
import { documentSamples, buildId } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert(process.argv[4], 'Pass the pair manifest, saved-control directory and compressed document archive');
const [manifest, controls, archive] = process.argv.slice(2).map(name => resolve(name));
const { output, fixtures, sample } = documentSamples('pptx', 'saved-pairs');
const { createPptxDocumentSession } = await session();
const index = readFileSync(manifest), raw = readFileSync(archive);
const pairs = JSON.parse(index);
const { pptxBySHA256 } = JSON.parse(gunzipSync(raw));
const audit = { build: buildId(), manifest: sha(index), archive: sha(raw), records: {} };
assert(Object.keys(pairs).length);
for (const pair of Object.values(pairs)) {
  for (const name of [pair.source, pair.file].filter(Boolean)) {
    assert(!name.startsWith('/') && !name.split('/').includes('..'), name);
  }
  assert.equal(pair.sha.length, 2);
  for (const hash of [...pair.sha, pair.packageDigest, pair.nestedDigest]) assert.match(hash, /^[a-f0-9]{64}$/u);
}
after(() => {
  assert.equal(sha(readFileSync(manifest)), audit.manifest);
  assert.equal(sha(readFileSync(archive)), audit.archive);
  writeFileSync(join(output, 'comparisons.json.gz'), gzipSync(JSON.stringify(audit)), { flag: 'wx' });
});
for (const [id, pair] of Object.entries(pairs)) {
  test(id + ' read and compare the saved pair', () => {
    const read = () => [
      sample(pair.source),
      pair.file ? readFileSync(join(controls, pair.file)) : Buffer.from(pptxBySHA256[pair.sha[1]], 'base64'),
    ];
    const bytes = read();
    assert.deepEqual(bytes.map(sha), pair.sha, id);
    const docs = [];
    const row = audit.records[id] = { source: pair.source, sha: pair.sha, slides: pair.slides };
    try {
      for (const [i, data] of bytes.entries()) {
        const open = () => createPptxDocumentSession(id + '-' + i + '.pptx', data);
        if (i === 1 && pair.reject) {
          assert.throws(open, error => {
            assert.equal(error.name, 'PptxParseError');
            assert.equal(error.diagnostic.code, pair.reject);
            row.rejected = error.diagnostic;
            return true;
          });
          return;
        }
        const doc = open();
        docs.push(doc);
        assert.equal(doc.ast().presentation.slides.length, pair.slides);
      }
      const [original, resaved] = docs;
      function compare(current, base, query = {}) {
        const result = current.compare({ against: { id: 'other' }, limit: 100, ...query }, false, base);
        assert.equal(result.revision, 0);
        const { differences, counts } = result.pptx;
        assert.equal(differences.total, Object.values(counts).reduce((x, y) => x + y, 0));
        assert.equal(differences.items.length, Math.min(100, differences.total));
        assert(!differences.items.some(item => item.restore), id);
        const firstPageSha = sha(JSON.stringify(differences.items));
        const selected = query.page ? current.ast().presentation.slides[query.page - 1].id : undefined;
        if (selected) assert.equal(result.pptx.slideId, selected);
        const rows = [...differences.items];
        while (rows.length < differences.total) {
          const next = current.compare({
            against: { id: 'other' }, ...query, offset: rows.length, limit: 100,
            snapshot: result.pptx.current.snapshot, baselineSnapshot: result.pptx.baseline.snapshot
          }, false, base);
          assert.equal(next.revision, 0);
          assert.equal(next.pptx.current.snapshot, result.pptx.current.snapshot);
          assert.equal(next.pptx.baseline.snapshot, result.pptx.baseline.snapshot);
          assert.deepEqual(next.pptx.counts, counts);
          assert.equal(next.pptx.differences.total, differences.total);
          assert.equal(next.pptx.differences.offset, rows.length);
          assert.equal(next.pptx.differences.items.length, Math.min(100, differences.total - rows.length));
          rows.push(...next.pptx.differences.items);
        }
        assert.equal(rows.length, differences.total);
        assert(!rows.some(item => item.restore));
        if (selected) {
          for (const item of rows) {
            assert.equal(item.slideId, selected, id + ' page ' + query.page + ' scope ' + item.kind);
            assert.notEqual(item.kind, 'presentation');
          }
        }
        return {
          total: differences.total, counts, firstPageSha, allPagesSha: sha(JSON.stringify(rows)),
          pagesRead: Math.max(1, Math.ceil(rows.length / 100))
        };
      }
      for (const doc of docs) assert.equal(compare(doc, doc).total, 0, id);
      row.forward = compare(resaved, original);
      row.reverse = compare(original, resaved);
      assert.equal(row.forward.total, row.reverse.total, id);
      const pages = Array.from({ length: pair.slides }, (_, i) => i + 1);
      row.isolation = [];
      for (const page of pages) {
        const result = compare(resaved, original, { page });
        const reverse = compare(original, resaved, { page });
        row.isolation.push({ page, ...result, reverse });
      }
    } finally {
      for (const doc of docs) doc.close();
      assert.deepEqual(read().map(sha), pair.sha, id);
    }
  });
}
test('Independent OPC, slide and nested workbook comparison', () => {
  verifyParts('saved-pair-parts', [manifest, fixtures, controls, archive, join(output, 'parts.json.gz')], { schemas: false });
});
