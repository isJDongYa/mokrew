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
// Run after check-pptx-source-attributes with the same catalog, installation and output root.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { declarationSamples } from './pptx-checks/support/declaration-samples.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const { directory, output, fixtures, sample, catalog } = declarationSamples('source-bindings');
const prior = join(output, '..', 'pptx-source-attributes');
const read = path => JSON.parse(readFileSync(path, 'utf8'));
const official = catalog('来源与版本');
const sources = catalog('源包与编译').records;
const previous = read(join(prior, 'catalogs.json'));
assert.equal(previous.build, buildId());
assert.equal(previous.catalogs['源包与编译'], read(join(output, 'catalogs.json')).catalogs['源包与编译']);
assert.equal(read(join(prior, 'summary.json')).observations, 1278);
assert.ok(process.argv[3], 'Pass the official Open Packaging Conventions schema ZIP');
const opc = resolve(process.argv[3]);

test('Published declaration positions in original and saved packages', () => {
  const metadata = read(join(prior, 'metadata.json'));
  const selected = sources.filter(row => Object.hasOwn(metadata, row.name.replace(/\.pptx$/, '.json')));
  assert.equal(selected.length, 35);
  for (const { name, hash } of selected) assert.equal(sha256(sample(name)), hash);
  const hash = sha256(readFileSync(opc));
  assert.equal(hash, 'e5a0a7c1f43ac8b8f66d850f48545c2ead09f6d632bb8539fab79962c7fd55df');
  assert.ok(official.PK['opc-coreProperties.xsd']);
  verifyParts('source-binding-parts', [directory, fixtures, prior, output, opc]);
  const results = read(join(output, 'independent.json'));
  assert.equal(results.counts.bindings, 3834);
  assert.equal(sha256(readFileSync(opc)), hash);
  for (const { name, hash } of selected) assert.equal(sha256(sample(name)), hash);
  writeFileSync(join(output, 'summary.json'), JSON.stringify({ opc: hash, ...results.counts }) + '\n');
});
