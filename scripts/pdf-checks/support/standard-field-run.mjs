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
import { readFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { auditFiles } from './arlington-audit.mjs';
import { out } from './runtime.mjs';
import { fieldTrials } from './standard-field-trials.mjs';
import sources from './standard-sources.json' with { type: 'json' };
import { verify } from './standard-verify.mjs';

export async function runTrials(label, inputs, options) {
  const selected = inputs.map(value => {
    if (Object.hasOwn(sources, value)) return { name: value + '.pdf', ...sources[value] };
    assert.match(value, /\.pdf$/iu);
    const name = basename(value);
    assert.doesNotMatch(name, /^F\d+\.pdf$/iu, 'Use a registered source ID for an original witness');
    return { name, path: resolve(value) };
  });
  const report = join(out, label), dir = join(report, 'trials');
  const { trials } = await auditFiles(join(label, 'audit'), selected, {
    containers: options.containers,
    start: check => fieldTrials({ ...options, report, verify: check }),
  });
  verify('reopened-fields', dir);
  console.log(label, trials.priority, trials.passed.length, 'verified,', trials.incomplete.length, 'pending');
  assert.deepEqual(trials.incomplete.map(row => row.id), [], 'Missing or rejected field trials');
  const read = id => JSON.parse(readFileSync(join(dir, id + '.json'), 'utf8'));
  assert.deepEqual(Object.keys(read('independent').passed).sort(), trials.passed);
  return trials.passed.map(id => ({ ...read(id), dir }));
}
