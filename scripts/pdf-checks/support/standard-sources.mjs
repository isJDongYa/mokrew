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
import sources from './standard-sources.json' with { type: 'json' };
import { sample, sha } from './runtime.mjs';

export function witness(id) {
  const row = sources[id];
  assert.ok(row, 'Unknown PDF source ' + id);
  const bytes = sample(row.file);
  assert.equal(sha(bytes), row.sha256, id + ' ' + row.file);
  return bytes;
}
