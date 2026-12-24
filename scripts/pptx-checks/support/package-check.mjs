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
import { execFileSync } from 'node:child_process';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildId, documentSamples } from '../../document-check.mjs';

// Reuse the existing native editor suite as the only writer. A fresh
// directory keeps previous reports out of independent package scans.
export function packageCheck(name, originals) {
  const { fixtures, sample, output } = documentSamples('pptx', name + '-packages');
  const out = mkdtempSync(join(output, 'run-'));
  const script = fileURLToPath(new URL('../../check-pptx-' + name + '.mjs', import.meta.url));
  const env = { ...process.env };
  delete env.NODE_TEST_CONTEXT;
  function run(...options) {
    for (const file of originals) sample(file);
    execFileSync(process.execPath, [script, fixtures, out, ...options], { env, stdio: 'inherit' });
    for (const file of originals) sample(file);
  }
  writeFileSync(join(out, 'build.sha256'), buildId() + '\n');
  return { fixtures, out, run };
}
