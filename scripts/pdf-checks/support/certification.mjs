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
import {execFileSync} from 'node:child_process';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import assert from 'node:assert/strict';
import {sample, sha, verifier} from './runtime.mjs';

const controls = {
  fill: ['arch07-test-fill-6e503e57980b09.pdf', '4555b9b3f6948f503639d04a84a1f78de9d03ea4ad980869d8060d55025771b2'],
  annotation: ['arch07-test-annotation-b8b6cfb6366431.pdf', '5abdcf22499baf3fa4126dc21f39afefed523ca8e3116fedec92ef2126ae63a5']
};

export function certification(kind) {
  const directory = process.env.MOKREW_PDF_TEST_ROOTS;
  assert.ok(directory, 'Set MOKREW_PDF_TEST_ROOTS to the public fixture certificate directory');
  const [name, digest] = controls[kind];
  const file = join(directory, kind+'-test-root.pem');
  const root = readFileSync(file, 'utf8');
  assert.equal(sha(root), digest);
  const bytes = sample(name);
  assert.ok(name.endsWith(sha(bytes).slice(0, 14)+'.pdf'));
  return {name, file, bytes, trust:{trustAnchors:[root], includeValidationEvidence:false}};
}

export function certifyFiles(script, ...args) {
  const file = fileURLToPath(new URL(script+'.py', import.meta.url));
  execFileSync(verifier, [file, ...args], {stdio:'inherit'});
}
