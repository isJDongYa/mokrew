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
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { buildId } from '../document-check.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fixtures, out, sample, sha, verifier } from './support/runtime.mjs';

test('Preserve the background and distinguish fixed positioning from inline reflow',()=>{
  const name='pdf-ui-visual-native-backgrounds-20261210.pdf';
  const source=sha(sample(name));
  const script=fileURLToPath(new URL('./support/text-preservation.py',import.meta.url));
  execFileSync(verifier,[script,out,join(fixtures,name),desktopOutputs('sourceRevision-image'),
    desktopOutputs('pdfKeepText'),desktopOutputs('pdfFlowText'),buildId()],{stdio:'inherit',timeout:90000});
  assert.equal(sha(sample(name)),source);
});

test('Invert the desktop hit inside a rotated form and check shared calls independently',()=>{
  const saved=desktopOutputs('rotatedInstance');
  const {name,original}=JSON.parse(readFileSync(join(saved,'session.json')));
  assert.equal(sha(sample(name)),original);
  const script=fileURLToPath(new URL('./support/rotated-instance.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,saved,out,buildId()],{stdio:'inherit',timeout:90000});
  assert.equal(sha(sample(name)),original);
});
