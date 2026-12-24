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
// Apply every archived probe to the same declaration under ECMA and ISO schemas.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
import { sharedCases } from './pptx-checks/support/shared-declarations.mjs';
import { checkProbes, preserveHosts } from './pptx-checks/support/typed-probes.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const { directory, fixtures, output, source, read, record, checked, records } = sharedCases('shared-probes');
const independent = mode => verifyParts('shared-probe-parts', [mode, directory, fixtures, output]);
independent('plan');
const { cases, counts } = read('iso');
let completed = 0;
for (const [key, row] of Object.entries(records)) {
  test('Shared declaration constraints and preservation ' + key, async () => {
    const name = key.replace('/', '-');
    const data = source(key);
    const entries = readOoxmlArchive(data);
    const probes = {}, parts = new Set();
    for (const [id, item] of Object.entries(row.witnesses)) {
      const { iso, semantic } = cases[key][id];
      assert.equal(iso.length, item.probes.length);
      const mutations = item.probes.map((probe, i) => [...probe, iso[i], semantic[i]]);
      const results = checkProbes(entries, { ...item, probes: mutations });
      const valid = results.filter(([ecma]) => ecma.schemaValid ?? ecma.valid).length;
      assert.deepEqual([valid, results.length - valid, []],
        [item.report.passed, item.report.rejected, item.report.mismatches]);
      assert.equal(item.report.part, item.part);
      assert.equal(item.report.id, id);
      probes[id] = results;
      parts.add(item.part);
    }
    const copies = row.members ? [] : await preserveHosts(data, [...parts], output, name);
    record(name, { source: row.file, probes, copies });
    completed++;
  });
}

test('Shared declaration copies retain all active fields after both saves', () => {
  assert.equal(completed, 95);
  checked();
  independent('verify');
  record('summary', { sets: completed, constraints: counts, preserved: read('independent') });
});
