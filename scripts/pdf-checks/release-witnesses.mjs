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
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { buildId } from '../document-check.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fixtures, out, sample, sha, verifier } from './support/runtime.mjs';

test('Check recipient output, removed attachment, agent pages and desktop thumbnails together',()=>{
  const folder=join(dirname(out),'pdf-release-access');
  const record=JSON.parse(readFileSync(join(folder,'access.json')));
  const original='pdf-26-native-removal-and-revisions.pdf';
  assert.equal(sha(sample(original)),record.source);
  const script=fileURLToPath(new URL('./support/release-files.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,folder,desktopOutputs('releasedCopy'),out,buildId()],
    {stdio:'inherit',timeout:90000});
  assert.equal(sha(sample(original)),record.source);
});
