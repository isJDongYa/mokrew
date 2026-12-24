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
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';
import { buildId, documentSamples } from './document-check.mjs';

// Pass the directory containing the source manifest and declaration catalog.
// Use the same isolated Python verifier and ISO annexes as the math checks.
assert.ok(process.argv[2], 'Pass the presentation schema catalog directory');
const assets = resolve(process.argv[2]);
const { fixtures, output, sample } = documentSamples('pptx', 'drawing-schema');
const root = mkdtempSync(join(output, 'run-'));
const manifest = JSON.parse(readFileSync(join(assets, '源包与编译.json'), 'utf8'));
const originals = new Map(manifest.records.map(row => [row.id, row]));
function verifyOriginals() {
  for (const id of ['P224', 'P225', 'P226', 'P227']) {
    const { name, hash } = originals.get(id);
    assert.equal(createHash('sha256').update(sample(name)).digest('hex'), hash);
  }
}
verifyOriginals();
verifyParts('drawing-parts', [root, fixtures, process.execPath, assets]);
verifyOriginals();
writeFileSync(join(root, 'build.sha256'), buildId() + '\n');
console.log('Verified drawing output', root);
