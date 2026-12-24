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
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { fixtures, out, sample, sha, verifier } from './support/runtime.mjs';

const names = ['cms-recipient-certificate', 'aes-gcm-with-pdf-mac', 'aes-cbc-with-pdf-mac',
  'aes-gcm-without-mac', 'aes-cbc-with-object-streams'].map(type => 'comparison-38-' + type + '.pdf');
const orders = ['standard', 'compatibility'].flatMap(type => [56,96,128].map(bits => type + '-rc4-' + bits + '.pdf'));
orders.push('standard-rc4-96-labels.pdf', 'standard-rc4-96-signature-dictionary.pdf');

function verify(folder, expected) {
  const script = fileURLToPath(new URL('../check-documents.mjs', import.meta.url));
  const cases = join(folder, 'cases');
  const report = join(folder, 'documents.json');
  execFileSync(process.execPath, [script, cases, report], { stdio:'inherit', timeout:120000 });
  const rows = JSON.parse(readFileSync(report));
  const files = expected.map(name => join('__echoink_document_fixtures__', 'pdf', name));
  assert.deepEqual(rows.map(row => row.file).sort(), files.sort());
  for (const { file, failure, steps } of rows) {
    assert.equal(failure, undefined);
    assert.ok(steps.includes(file.endsWith(names[0]) ? 'expected-protected-pdf-recognition' : 'inspect-protection'), file);
  }
}

test('Inspect protected originals and the page-order restrictions on the eight registered samples', () => {
  const files = [...names, ...orders.map(name => join('arlington-legacy-rc4-page-order',name))];
  const folder = mkdtempSync(join(out, 'registered-'));
  for (const name of files) {
    const file = join(folder, 'cases', '__echoink_document_fixtures__', 'pdf', name);
    mkdirSync(dirname(file), { recursive:true });
    writeFileSync(file, sample(name), { flag:'wx' });
  }
  verify(folder, files);
});

test('Authenticate five generated controls and inspect the corresponding native declarations', () => {
  sample('pdf-38-linearized-first-window-and-hints.pdf');
  const folder = mkdtempSync(join(out, 'generated-'));
  const script = fileURLToPath(new URL('./support/security-declarations.py', import.meta.url));
  execFileSync(verifier, ['-B', script, fixtures, folder], { stdio:'inherit', timeout:90000 });
  const { files } = JSON.parse(readFileSync(join(folder, 'verified.json')));
  assert.deepEqual(Object.keys(files).sort(), [...names].sort());
  for (const name of names) {
    const path = join(folder, 'cases', '__echoink_document_fixtures__', 'pdf', name);
    assert.equal(sha(readFileSync(path)), files[name].sha256);
  }
  verify(folder, names);
});
