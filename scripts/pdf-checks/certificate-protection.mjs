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
import {fileURLToPath} from 'node:url';
import {identity} from './support/recipient-source.mjs';
import {engine, fixtures, out, sample, verifier} from './support/runtime.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';

import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';

const name = 'pdf-59-canal-print-range-and-paper.pdf';
const certs = join(fixtures,'certificate-85');
const reference = fileURLToPath(new URL('./support/recipient-copy.py', import.meta.url));
const witness = 'Native certificate protection witness';

test('PDF-E245 native PubSec AES-256 preserves the saved AST and scopes it to two CMS recipients', async () => {
  const { createPdf2DocumentSession } = await engine('editing/pdfDocumentSession');
  const { protectPdfCertificates } = await engine('document/pdfPublicKeyProtection');
  const { loadCertificateProtectedPdf, loadProtectedPdfForReading, summarizePdfAccess } = await engine('document/pdfDocumentAccess');
  const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
  const { readPdfDocumentModel } = await engine('pdfEngine');
  const fixture = sample(name);
  const editor = createPdf2DocumentSession(name,fixture);
  editor.apply({ kind:'pdf.appendText', pageNumber:1, x:25, y:25, fontSize:11, text:witness });
  const plan = { method:'certificate', certificates:['alina','bruno'].map(person=>sample(join('certificate-85',person+'.crt'))),
    permissions:['print','copy'], encryptMetadata:false };
  const bytes = await protectPdfCertificates(editor.serialize(),plan);
  const saved = join(out,'pdf-85-two-recipients-native.pdf');
  writeFileSync(saved,bytes);
  assert.equal(bytes.includes(Buffer.from(witness)), false);
  assert.deepEqual(sample(name),fixture);
  assert.throws(()=>loadProtectedPdfForReading(bytes),{code:'pdf-certificate-required'});
  await assert.rejects(loadCertificateProtectedPdf(bytes,identity('unrelated')),{code:'pdf-certificate-required'});
  await assert.rejects(loadCertificateProtectedPdf(bytes,{...identity('alina'),password:'wrong-test-password'}),{code:'pdf-certificate-required'});
  const locked = parsePdfDocumentModel(bytes);
  assert.deepEqual([locked.security.version,locked.security.filter,locked.security.subFilter],[5,'Adobe.PubSec','adbe.pkcs7.s5']);
  assert.equal(locked.security.publicKeyHandler.recipientEnvelopes[0].recipientCount,2);
  for (const person of ['alina','bruno']) {
    const reopened = await loadCertificateProtectedPdf(readFileSync(saved),identity(person));
    const access = summarizePdfAccess(reopened);
    assert.deepEqual([access.authenticatedAs,access.method,access.permissions,access.encryptMetadata], ['user','AESV3',['print','copy'],false]);
    const visual = await readPdfDocumentModel(saved,reopened);
    assert.equal(visual.pages.length,3);
    assert.ok(visual.pages[0].textItems.some(item=>item.text===witness));
    const checked = join(out, person+'-reference.pdf');
    const result = JSON.parse(execFileSync(verifier,[reference,saved,checked,certs,'two-recipients',person]));
    assert.equal(result.status,'USER');
    const text = execFileSync(verifier,['-c',
      'import sys, pymupdf; page = pymupdf.open(sys.argv[1])[0]; print(page.get_text())',checked],{encoding:'utf8'});
    assert.ok(text.includes(witness));
  }
});
