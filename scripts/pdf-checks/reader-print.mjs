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
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildId, packageFile } from '../document-check.mjs';
import { out, verifier, sample, sha } from './support/runtime.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';

test('PDF-K-227 macOS PDFKit selection, private pasteboard, widget updates and printing to file',()=>{
  const forms=desktopOutputs('pdfCoreAppearances');
  const edits=desktopOutputs('pdfAst');
  const proof=JSON.parse(readFileSync(join(edits,'pdf-ast-shared-edit-evidence.json')));
  assert.equal(proof.fixture,'pdf-50-canal-native-links-bookmarks-and-text.pdf');
  assert.equal(sha(sample(proof.fixture)),proof.originalSha256);
  assert.deepEqual(readFileSync(join(forms,'original-states.pdf')),
    sample('pdf-core-mokrew-k156-appearance-states-20261214-29d1.pdf'));
  const helper=fileURLToPath(new URL('./support/reader-print.py',import.meta.url));
  const qpdf=process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
  execFileSync(verifier,[helper,out,forms,edits,buildId(),qpdf],{timeout:60000,stdio:'inherit'});
});
