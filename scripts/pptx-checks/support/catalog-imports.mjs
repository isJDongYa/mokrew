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
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { buildId, documentSamples } from '../../document-check.mjs';
import { sha256 } from '../../pptx-external-agent-roundtrip.mjs';
import { verifyParts } from './verify-parts.mjs';

// The independent verifier prepares the inputs, then examines closed copies
// from the native editor. Both phases use the same pinned source catalog.
export function checkCatalogImports(suite, ids, verifier, inspect) {
  assert.ok(process.argv[2], 'Pass the presentation schema catalog directory');
  const assets = resolve(process.argv[2]);
  const { fixtures, sample, output } = documentSamples('pptx', suite);
  const out = mkdtempSync(join(output, 'run-'));
  const manifest = JSON.parse(readFileSync(join(assets, '源包与编译.json'))).records;
  const originals = ids.map(id => manifest.find(row => row.id === id));
  for (const {name, hash} of originals) assert.equal(sha256(sample(name)), hash);
  const independent = mode => verifyParts(verifier, [mode, assets, fixtures, out]);
  independent('plan');
  for (const {name, id} of originals) {
    const plan = JSON.parse(readFileSync(join(out, id + '-plan.json')));
    assert.equal(plan.id, id);
    assert.equal(plan.name, name);
    const result = inspect(out, plan, sample(name));
    writeFileSync(join(out, id + '-result.json'), JSON.stringify(result) + '\n');
  }
  independent('verify');
  for (const {name} of originals) sample(name);
  writeFileSync(join(out, 'build.sha256'), buildId() + '\n');
}
