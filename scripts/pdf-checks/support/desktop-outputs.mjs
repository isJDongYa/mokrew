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
import { join } from 'node:path';
import { buildId } from '../../document-check.mjs';

export function desktopOutputs(scenario) {
  assert.match(scenario,/^[A-Za-z][A-Za-z0-9]*(?:-[A-Za-z0-9]+)?$/u);
  const root=process.env.MOKREW_PDF_DESKTOP_RESULTS;
  assert.ok(root,'Set MOKREW_PDF_DESKTOP_RESULTS to the verified desktop output directory');
  const saved=join(root,scenario,'saved');
  assert.equal(readFileSync(join(saved,'build.sha256'),'utf8').trim(),buildId());
  assert.equal(readFileSync(join(saved,'exit-status.txt'),'utf8').trim(),scenario+' 0');
  return saved;
}
