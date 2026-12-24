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
// Source integrity only. Constructed cases and blind files keep separate identifiers.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { buildId, treeLock } from './document-check.mjs';
import baseline from './pdf-core-baseline.json' with { type: 'json' };
import publicFiles from './pdf-checks/support/public.json' with { type: 'json' };
import { sample, save, sha, verifier } from './pdf-checks/support/runtime.mjs';

const folder = process.env.MOKREW_PDF_CORPUS;
assert.ok(folder, 'Set MOKREW_PDF_CORPUS to the directory containing the controlled manifest and blind samples.');
const build = buildId();
assert.equal(sha(readFileSync(treeLock)), build);
const contents = readFileSync(join(folder, 'manifest.json'));
const manifest = sha(contents);
assert.equal(manifest, '824433d56d64038bf73a7fe276a24cedfccfe1a42c12a5b2f7574db9195c0a82');
const { samples } = JSON.parse(contents);
assert.equal(samples.length, 499);
assert.equal(new Set(samples.map(row => row.id)).size, samples.length);

const counts = { fixture: 373, minimal: 20, baseline: 80, unseen: 26, public: 8, holdout: 4 };
const groups = Object.fromEntries(Object.keys(counts).map(group => [group, []]));
const used = new Set();
function account(group, key, digest, bytes) {
  assert.equal(sha(bytes), digest, key);
  assert.ok(!used.has(digest), key);
  used.add(digest);
  groups[group].push({ key, sha256: digest, bytes: bytes.length });
}
assert.equal(baseline.count, counts.baseline);
assert.equal(baseline.cases.length, baseline.count);
assert.equal(new Set(baseline.cases.map(row => row.name)).size, baseline.count);
for (const row of samples) {
  if (row.group === 'unseen') continue;
  const original = sample(row.fixture);
  assert.equal(original.length, row.bytes, row.fixture);
  if (row.group === 'baseline') {
    const record = baseline.cases.find(item => item.name === row.fixture);
    assert.ok(record?.expected, row.fixture);
    assert.equal(record.sha256, row.sha256, row.fixture);
  }
  account(row.group, row.fixture, row.sha256, original);
}
for (const item of publicFiles) {
  assert.ok(item.source && item.category && item.risk && item.task && item.expected);
  assert.ok(['public', 'holdout'].includes(item.group));
  account(item.group, item.key, item.sha256, sample(item.name));
}
const blind = samples.filter(row => row.group === 'unseen');
const roots = blind.map(row => resolve(folder, row.id.slice(0, 16)));
assert.equal(new Set(roots).size, blind.length);
const rasterDigest = `import hashlib,json,sys
from pathlib import Path
from PIL import Image
def digest(path):
    with Image.open(Path(path)/"expected.png") as image:
        return hashlib.sha256(image.tobytes()).hexdigest()
print(json.dumps([digest(root) for root in sys.argv[1:]]))`;
const rasters = JSON.parse(execFileSync(verifier, ['-c', rasterDigest, ...roots], { encoding: 'utf8' }));
for (const [i, row] of blind.entries()) {
  assert.ok(row.controlled && row.oracle);
  assert.ok(['office-export', 'publication', 'sample-document', 'translated-report', 'chart'].includes(row.source));
  const original = readFileSync(join(roots[i], 'source.pdf'));
  assert.equal(original.length, row.bytes, row.id);
  assert.equal(sha(readFileSync(join(roots[i], 'expected.txt'))), row.oracle.glyphText, row.id);
  assert.equal(rasters[i], row.oracle.pixels, row.id);
  account(row.group, row.id, row.sha256, original);
}
for (const [group, n] of Object.entries(counts)) assert.equal(groups[group].length, n, group);
save('sources', { build, manifest, counts, groups });
