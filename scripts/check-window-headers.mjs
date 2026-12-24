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

export async function checkWindowHeaders(evaluate) {
  const headers = await evaluate(`Array.from(document.querySelectorAll('.dock'), dock => ({
    window: dock.dataset.window,
    height: dock.querySelector('.tabrow, .navigator-head')?.getBoundingClientRect().height
  }))`);
  assert.ok(headers.length, 'expected at least one visible workbench window');
  for (const header of headers) assert.equal(header.height, 34, header.window + ' should use the shared workbench header height');
}
