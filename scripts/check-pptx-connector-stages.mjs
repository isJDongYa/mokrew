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
// Replay both generations with the standard shape controls. The independent
// reader then checks each closed package, including the archived desktop saves.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { gunzipSync } from 'node:zlib';
import { buildId, documentSamples } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { shapeCases } from './pptx-handoff-shapes.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert(process.argv[2], 'Pass the directory containing connections.json.gz and the recorded packages');
const directory = resolve(process.argv[2]);
const { output, sample } = documentSamples('pptx', 'connector-stages');
const record = readFileSync(join(directory, 'connections.json.gz'));
assert.equal(sha256(record), '3fdc808987bdde52520284db4c3fea791be26dfd22ae733609c20cd0ccb472fc');
const { sources } = JSON.parse(gunzipSync(record));
const replay = fileURLToPath(new URL('./check-pptx-handoff-stages.mjs', import.meta.url));
const build = buildId();
assert.equal(Object.keys(sources).length, 2);

for (const [name, { native }] of Object.entries(sources)) {
  const stage = name === 'original' ? 'original' : 'resaved';
  test(stage + ' P130 and P131 shape edits, undo, redo and cold saves', () => {
    const inputs = join(directory, stage), dest = join(output, stage);
    for (const code of ['P130', 'P131']) {
      const bytes = readFileSync(join(inputs, shapeCases[code]));
      assert.equal(sha256(bytes), native[code].source);
      if (stage === 'original') assert.deepEqual(bytes, sample(shapeCases[code]));
    }
    execFileSync(process.execPath, ['--test-name-pattern=^(P130|P131) ', replay, inputs, dest], {
      stdio: 'inherit', env: { ...process.env, MOKREW_HANDOFF_UI_SET: 'objects' },
    });
    for (const code of ['P130', 'P131']) {
      const actual = JSON.parse(readFileSync(join(dest, code, 'report.json')));
      assert.deepEqual(actual, { ...native[code], tree: build });
      assert.equal(sha256(readFileSync(join(inputs, shapeCases[code]))), native[code].source);
    }
  });
}

test('Bindings and nested transforms in each original and saved file', () => {
  assert.deepEqual(readFileSync(join(directory, 'connections.json.gz')), record);
  verifyParts('connector-stages', [directory, output, build], { schemas: false });
});
