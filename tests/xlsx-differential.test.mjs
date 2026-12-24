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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { checkEntries, checkOutputs } from '../scripts/xlsx-differential.mjs';

const hash = 'a'.repeat(64);
const result = { hash, parts: 2, nodes: 1 };
const branch = { permission: 'denied', retry: 'one-edit', invalid: 'XLSX_UNSUPPORTED_PROTOCOL',
  stale: 'XLSX_STALE_REVISION', reuse: 'XLSX_REQUEST_REUSED' };
const replay = { passed: true, kinds: ['sheet.setCell'], session: result, agent: result, human: result,
  branches: { permission: 'denied', invalid: 'rejected', stale: 'rejected',
    human: { ...branch, history: 'agent' }, agent: { ...branch, history: 'human' } } };

test('a success flag cannot hide divergent workbook effects, content or failed permission checks', () => {
  const refusal = { code: 'XLSX_UNSAFE_SAVE', unchanged: true, issues: [{ code: 'invalid-relationship',
    object: 'xl/worksheets/_rels/sheet1.xml.rels#rSurveyUriDiagnostic', effect: 'blocked' }] };
  const control = { script: 'object-identities.mjs', kinds: ['sheet.addShape'], control: 'unsafe-relationship',
    branches: replay.branches, session: refusal, human: refusal, agent: refusal };
  const fixed = { ...replay, script: control.script, kinds: control.kinds };
  const rows = [...Array(209).fill(replay), control, fixed];
  assert.throws(() => checkEntries([...Array(210).fill(replay), fixed, { ...control, agent: { ...refusal, unchanged: false } }]), assert.AssertionError);
  assert.throws(() => checkEntries([...Array(211).fill(replay), control]), assert.AssertionError);
  checkEntries([...rows, replay]);
  for (const bad of [{ passed: false }, { human: { ...result, parts: 1 } },
    { agent: { ...result, hash: 'b'.repeat(64) } }, { branches: { ...replay.branches, stale: 'ignored' } }])
    assert.throws(() => checkEntries([...rows, { ...replay, ...bad }]), assert.AssertionError);
});

test('an unsafe part must be refused by both writers and followed by a successful repaired case', () => {
  const invalid = { code: 'XLSX_UNSAFE_SAVE', issues: [{ code: 'invalid-relationship',
    object: 'xl/worksheets/_rels/sheet1.xml.rels#rSurveyUriDiagnostic', effect: 'blocked' }] };
  const shape = { script: 'object-identities.mjs', kinds: ['sheet.addShape'], ast: hash };
  const refused = { ...shape, failures: { incremental: invalid, full: invalid } };
  const good = { ...shape, full: hash, incremental: hash, unplanned: [], sameAst: true, sameFiles: true };
  const rows = Array(231).fill({ ...good, script: 'core.mjs' });
  assert.equal(checkOutputs([...rows, refused, good]), 1);
  for (const tail of [[good], [refused], [refused, refused, good],
    [{ ...refused, failures: { full: invalid } }, good], [{ ...refused, script: 'other.mjs' }, good],
    [refused, { ...good, unplanned: ['xl/styles.xml'] }], [refused, { ...good, full: 'b'.repeat(64) }]])
    assert.throws(() => checkOutputs([...rows, ...tail]), assert.AssertionError);
});
