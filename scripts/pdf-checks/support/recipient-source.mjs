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
import {execFileSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {fixtures,out,verifier,sample} from './runtime.mjs';
import {witness} from './standard-sources.mjs';

const profiles={F203:'attachment-only',F204:'legacy-recipients',F190:'attached-mac',F191:'certificate-mac'};
const build=fileURLToPath(new URL('./author-recipients.py',import.meta.url));
const certificates=join(fixtures,'certificate-85');
export const identity = name => ({bundle:sample('certificate-85/'+name+'.p12'),password:'synthetic-only-85'});

export function recipientSource(id,source) {
  const profile=profiles[id];
  assert.ok(profile);
  if(source==='registered')return witness(id);
  assert.equal(source,'generated');
  const input=join(out,id+'-message.pdf');
  writeFileSync(input,witness('F208'));
  execFileSync(verifier,[build,input,certificates,out,profile]);
  return readFileSync(join(out,profile+'.pdf'));
}

export function checkRecipients(model,id) {
  if(id==='F190') {
    assert.equal(model.security.integrity.location,'AttachedToSig');
    const ref=model.trailer.entries.AuthCode.entries.SigObjRef;
    assert.equal(model.security.integrity.signatureRef,ref.objectNumber+':'+ref.generationNumber);
    assert.equal(model.resolve(ref).entries.Type.value,'Sig');
    return;
  }
  const dictionary=model.resolve(model.trailer.entries.Encrypt).entries;
  const location={F203:'DefEmbeddedFile',F204:'Encrypt',F191:'DefaultCryptFilter'}[id];
  assert.equal(dictionary.SubFilter.value,id==='F204'?'adbe.pkcs7.s4':'adbe.pkcs7.s5');
  assert.ok(model.security.publicKeyHandler.recipientEnvelopes.some(entry=>
    entry.location===location && entry.format==='CMS EnvelopedData'));
  if(id==='F191')assert.equal(model.security.integrity.kdfSaltBytes,32);
}
