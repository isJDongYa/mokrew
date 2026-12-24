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

// Run after the form-text, image-impact, optional-data and xref-locations suites.
function check(name,source,...others){
  const folder=join(dirname(out),'pdf-'+source);
  for(const [key,digest] of Object.entries(JSON.parse(readFileSync(join(folder,'input-hashes.json'))))){
    assert.equal(sha(sample(key)),digest);
  }
  const script=fileURLToPath(new URL('./support/'+name+'.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,folder,out,buildId(),...others],{stdio:'inherit',timeout:90000});
}

test('Every compressed or direct object matches its physical xref entry',()=>check('xref-locations','xref-locations'));
test('Six image replacement outputs preserve the shared source and page references',()=>check('image-impact','image-impact'));
test('Single and nested form edits round-trip through the desktop and the engine',()=>{
  check('form-branches','form-text',desktopOutputs('formTextRevision-single'),desktopOutputs('formTextRevision-nested'));
});
test('Reopen inherited resources, both shared widgets and the four independent cleanup selections',()=>{
  const shared=desktopOutputs('pdfSharedWidget');
  const form=JSON.parse(readFileSync(join(shared,'shared.json')));
  assert.equal(sha(sample(form.file)),form.original);
  const optional=join(dirname(out),'pdf-optional-data');
  const selection=JSON.parse(readFileSync(join(optional,'selection.json')));
  assert.equal(sha(sample(selection.file)),selection.sha);
  check('revision-witnesses','image-impact',shared,optional);
});
