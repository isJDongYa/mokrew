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
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { docxSuites, followups, schemaChecks } from '../scripts/docx-suites.mjs';
import { documentRunEvidence, verifyDocumentRun } from '../scripts/document-run-evidence.mjs';

test('run the actual DOCX suites and keep dependent checks separate',()=>{
  const suites=docxSuites();
  for (const script of suites.values()) assert.ok(existsSync(script),script);
  assert.equal(suites.get('docx-layers'),'tests/docx-layers.test.mjs');
  assert.equal(suites.get('core'),'scripts/docx-checks/core.mjs');
  assert.equal(suites.get('hidden'),'scripts/docx-checks/parts/hidden.mjs');
  assert.equal(suites.get('drawing-options'),'scripts/docx-checks/drawing/drawing-options.mjs');
  assert.deepEqual(followups('wordProfile','saved'),[{task:'cache-handover',args:['saved','saved/cold.json']}]);
  assert.equal(followups('table-look','saved').length,4);
  assert.equal(followups('schema-editions','saved')[0].task,'edition-labels');
  for (const name of [...schemaChecks,'wml-cases','fixture','chart-objects','table-bands','note-revision']) assert.ok(!suites.has(name));
});

test('evidence ties an observed passing assertion to its source, log and complete run',t=>{
  const directory=mkdtempSync(join(tmpdir(),'document-evidence-'));
  t.after(()=>rmSync(directory,{recursive:true,force:true}));
  const script=join(directory,'suite.mjs'),log=join(directory,'run.log');
  writeFileSync(script,'original');
  const record={script,scriptHash:createHash('sha256').update('original').digest('hex'),directory:'.',code:0,name:'suite'};
  const capture=problems=>documentRunEvidence(directory,{build:'app',scripts:[record],problems,
    idPattern:/(DOCX-K-)(\d{3}(?:\/\d{3})*)/gu});
  writeFileSync(log,'✔ DOCX-K-001/005 text\n﹣ DOCX-K-002 not run\n');
  capture([]);
  assert.deepEqual(verifyDocumentRun(directory,'--check'),{build:'app',suites:1,ids:2});
  assert.equal(verifyDocumentRun(directory,'DOCX-K-005').evidence[0].name,'suite');
  assert.throws(()=>verifyDocumentRun(directory,'DOCX-K-002'),/No assertion/);
  writeFileSync(log,'changed');
  assert.throws(()=>verifyDocumentRun(directory,'--check'),/log changed/);
  capture(['unbalanced trace']);
  assert.throws(()=>verifyDocumentRun(directory,'--check'),/Incomplete/);
  capture([]);
  writeFileSync(script,'edited');
  assert.throws(()=>verifyDocumentRun(directory,'--check'),/source changed/);
});
