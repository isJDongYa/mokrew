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

// Run after derived-copies against matching organizedCopy, copyOrigin and printSave sessions.
test('Reopen page selections, independent clean copies, printed and normally saved pages',()=>{
  const branch=join(dirname(out),'pdf-derived-copies');
  const selection=desktopOutputs('organizedCopy'),cleanup=desktopOutputs('copyOrigin');
  for(const [folder,name] of [[selection,'extraction'],[cleanup,'cleanup']]){
    const record=JSON.parse(readFileSync(join(folder,name+'.json')));
    assert.equal(sha(sample(record.file)),record.source);
  }
  const script=fileURLToPath(new URL('./support/derived-files.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,branch,out,selection,cleanup,desktopOutputs('printSave'),buildId()],
    {stdio:'inherit',timeout:90000});
});
