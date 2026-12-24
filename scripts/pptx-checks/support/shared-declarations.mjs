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
// Replay the same 95 archived sets against the current installation. No application code is read from the archive.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { sha256 } from '../../pptx-external-agent-roundtrip.mjs';
import { declarationSamples } from './declaration-samples.mjs';

export function sharedCases(suite) {
  const samples = declarationSamples(suite);
  const { output, sample, catalog } = samples;
  assert.ok(process.argv[3], 'Pass the reference directory with standard-shared.json');
  const path = resolve(process.argv[3], 'standard-shared.json');
  const bytes = readFileSync(path);
  const hash = sha256(bytes);
  assert.equal(hash, '1ed1701b9adc5f9c458d4e2c8242540a954bec348714b09cee9a436cf5fbd773');
  const { records, issues } = JSON.parse(bytes);
  assert.equal(Object.keys(records).length, 95);
  assert.deepEqual(issues, []);
  const declarations = catalog('规范条款与值域');
  const sources = new Map(catalog('源包与编译').records.map(row => [row.id, row]));
  function read(key) {
    return JSON.parse(readFileSync(join(output, key + '.json'), 'utf8'));
  }
  function record(key, data) {
    writeFileSync(join(output, key + '.json'), JSON.stringify(data) + '\n');
  }
  function source(key) {
    const row = records[key];
    const ref = sources.get(key.split('/').at(-1));
    assert.deepEqual(row.file, { name: ref.name, sha256: ref.hash });
    const data = sample(ref.name);
    assert.equal(sha256(data), ref.hash);
    return data;
  }
  record('reference', { path, sha256: hash });
  function checked() {
    assert.equal(sha256(readFileSync(path)), hash);
    for (const [name, expected] of Object.entries(read('input-hashes'))) {
      assert.equal(sha256(sample(name)), expected);
    }
  }
  return { ...samples, records, declarations, read, record, source, checked };
}
