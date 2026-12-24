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
import { fileURLToPath } from 'node:url';
import { packageFile } from '../../document-check.mjs';

// The independent verifier reads only closed copies. Isolate imports from
// the user's Python environment and disable bytecode in the source tree.
export function verifyParts(name, args, { schemas = true } = {}) {
  const verifier = fileURLToPath(new URL(name + '.py', import.meta.url));
  const inputs = ['-I', '-B', verifier, ...args];
  if (schemas) {
    const alternate = process.env.MOKREW_OOXML_2026_SCHEMA_DIR;
    assert.ok(alternate, 'Set MOKREW_OOXML_2026_SCHEMA_DIR to the directory containing both ISO archives');
    inputs.push(packageFile('document/assets/ooxml-schemas'), alternate);
  }
  execFileSync(process.env.MOKREW_PPTX_PYTHON ?? 'python3', inputs, { stdio: 'inherit' });
}
