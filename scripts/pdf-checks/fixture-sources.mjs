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
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { fixtures, out, sample, save, sha, verifier } from './support/runtime.mjs';

const groups = [
  ['syntax-fixtures', [
    'pdf-36-lexical-objects-and-extensions.pdf', 'comparison-38-page-tree-cycle.pdf',
    'pdf-37-hybrid-reference-and-filter-pipeline.pdf', 'comparison-38-startxref-drift.pdf',
    'comparison-38-brotli-extension-registry.pdf', 'comparison-38-predefined-font-encodings.pdf',
  ]],
  ['filter-fixtures', [
    'comparison-38-native-image-filters.pdf', 'comparison-38-damaged-image-filters.pdf',
    'comparison-38-damaged-data-filters.pdf',
  ]],
  ['form-fixtures', [
    'pdf-73-saved-calculated-fields.pdf', 'comparison-73-xfa-static-fallback.pdf',
    'comparison-73-xfa-dynamic-shell.pdf', 'form-73-harbor-exchange.fdf', 'form-73-harbor-exchange.xfdf',
  ]],
  ['annotation_fixture', ['pdf-68-passive-media-and-print-annotations.pdf'],
    ['comparison-53-verapdf-4e-annotation-pass.pdf']],
  ['tagged-fixture', ['pdf-76-print-marks-and-tagged-destinations.pdf']],
  ['model-fixture', ['pdf-81-initial-gltf-and-step-geometry.pdf']],
];

for (const [name, files, sources = []] of groups) {
  test('Rebuild registered PDF samples with ' + name, () => {
    for (const file of [...files, ...sources]) sample(file);
    const folder = mkdtempSync(join(out, name + '-'));
    const script = fileURLToPath(new URL('./support/' + name + '.py', import.meta.url));
    execFileSync(verifier, ['-B', script, fixtures, folder], { stdio:'inherit', timeout:90000 });
    assert.deepEqual(readdirSync(folder).sort(), [...files].sort());
    const hashes = {};
    for (const file of files) {
      const original = sample(file);
      const rebuilt = readFileSync(join(folder,file));
      hashes[file] = sha(rebuilt);
      assert.equal(hashes[file], sha(original), file);
      assert.ok(rebuilt.equals(original), file);
    }
    save(name, hashes);
  });
}
