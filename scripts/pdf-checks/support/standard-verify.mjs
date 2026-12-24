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
import { fileURLToPath } from 'node:url';
import { verifier } from './runtime.mjs';

export function verify(name, ...args) {
  const script = fileURLToPath(new URL('./standard-' + name + '.py', import.meta.url));
  execFileSync(verifier, [script, ...args], { stdio: 'inherit' });
}
