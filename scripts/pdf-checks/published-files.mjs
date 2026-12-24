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
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fixtures, out, sample, sha, verifier } from './support/runtime.mjs';

test('Reopen the seven desktop export scenarios and check redaction, signing and print geometry',()=>{
  const folders=Object.fromEntries(['pdf25Marks','pdf26Redaction','pdf26Cleanup','pdf30Appearance',
    'pdf31Signing','pdfPrintLayout','pdfBatchPrint'].map(name=>[name,desktopOutputs(name)]));
  const names=[
    'pdf-20-scanned-registration-and-ocr.pdf','pdf-25-release-review-redaction-marks.pdf',
    'pdf-30-signature-fields-and-appearances.pdf','pdf-31-control-room-signoff.pdf',
    'pdf-59-canal-print-range-and-paper.pdf','pdf-77-calibrated-rectilinear-measurement.pdf',
  ];
  const marked=readdirSync(folders.pdf26Redaction).filter(n=>n.endsWith('-redacted.pdf'));
  assert.equal(marked.length,6);
  names.push(...marked.map(n=>n.replace(/-redacted\.pdf$/u,'.pdf')));
  const baseline=names.map(name=>sha(sample(name)));
  const source=sample(names[4]);
  const reopened=readFileSync(join(folders.pdfPrintLayout,'pdf-59-native-source-reopened.pdf'));
  assert.ok(reopened.length>source.length);
  assert.equal(sha(reopened.subarray(0,source.length)),sha(source));
  const script=fileURLToPath(new URL('./support/published-files.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,out],{
    input:JSON.stringify(folders),stdio:['pipe','inherit','inherit'],timeout:150000,
  });
  const records=JSON.parse(readFileSync(join(out,'outputs.json')));
  assert.equal(Object.keys(records).length,20);
  assert.deepEqual(names.map(name=>sha(sample(name))),baseline);
});
