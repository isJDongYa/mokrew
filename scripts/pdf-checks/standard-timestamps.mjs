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
import {after} from 'node:test';
import {verify} from './support/standard-verify.mjs';
import assert from 'node:assert/strict';
import {fixtures, out, sample, sha, save, engine, compile} from './support/runtime.mjs';
import {strict, store, open} from './support/standard-session.mjs';
const {inspectPdfSignatures}=await engine('document/pdfSignatureInspection');
const evidenceNow=new Date('2026-12-01T23:10:00Z');
const root=sample('test-30-signature-root.pem').toString();
const original=globalThis.fetch;
let requests=0;
globalThis.fetch=()=>{requests++;throw Error('Network not permitted during offline checks')};
try {
    for(const [code,name,mode,revocationAtProof,revocationNow] of [
        ['013','comparison-32-document-timestamp.pdf','trusted','good','unknown'],
        ['013','comparison-32-document-timestamp.pdf','altered','unknown','unknown'],
        ['013','comparison-32-document-timestamp.pdf','untrusted','unknown','unknown'],
        ['014','pdf-33-offline-signature-validation.pdf','trusted','good','good'],
        ['014','pdf-33-offline-signature-validation.pdf','untrusted','unknown','unknown'],
        ['014','pdf-33-offline-signature-validation.pdf','altered','unknown','unknown'],
        ['014','comparison-33-marked-revocation-proof.pdf','revoked','revoked','revoked'],
        ['014','comparison-33-revoked-after-verified-time.pdf','later','good','revoked'],
        ['014','comparison-33-no-verified-time.pdf','missing','unknown','unknown'],
        ['014','comparison-33-forged-status-proof.pdf','forged','unauthenticated','unauthenticated'],
        ['014','comparison-33-nonmatching-validation-time.pdf','stale','unavailable-date','good'],
    ]) {
        const source=sample(name);
        const id='S05-'+code+'-'+mode;
        const changed=Buffer.from(source);
        if(mode==='altered'){
            // Change one byte of the second-line binary comment, preserving all xref offsets.
            assert.equal(changed[9],37);
            changed[10]^=1;
        }
        const bytes=store(id,changed);
        const selected=code==='013'?'timestamp':'cades';
        const trustAnchors=mode==='untrusted'?[]:[root];
        const inspect=async a=>(await inspectPdfSignatures(a.model,{trustAnchors,evidenceNow})).entries.find(x=>x.scheme===selected);
        const row=await inspect(strict(bytes));
        assert.equal(row.integrity,mode==='altered'?'invalid':'valid');
        assert.equal(row.rangeStatus,'covered');
        const [,prefix,suffix,length]=row.byteRange;
        assert.ok(prefix<suffix&&suffix+length<=bytes.length);
        if(code==='013'){
            assert.equal(suffix+length,bytes.length);
            assert.equal(row.timestamp.status,mode==='altered'?'invalid':mode);
            assert.equal(row.offlineVerification.time,mode==='trusted'?'document':mode==='altered'?'unknown':'untrusted');
            assert.equal(row.declaredDate,undefined);
        } else if(mode!=='altered'){
            assert.equal(row.trust,mode==='untrusted'?'untrusted':'trusted');
            assert.equal(row.offlineVerification.certificateAtInspection,'within-validity');
            if(mode==='missing')assert.equal(row.validationEvidence.status,'missing-trusted-time');
        }
        assert.equal(row.offlineVerification.revocationAtProof,revocationAtProof);
        assert.equal(row.offlineVerification.revocationNow,revocationNow);
        assert.throws(()=>open(name,bytes),{code:'PDF_SIGNED_EDITING_BLOCKED'});
        const sourceAst=strict(bytes);
        assert.throws(()=>compile(sourceAst,{mode:'full'}),{code:'signature'});
        const output=store(id+'-reopened',compile(sourceAst));
        assert.deepEqual(output,bytes);
        assert.deepEqual(await inspect(strict(output)),row);
        assert.deepEqual(sample(name),source);
        save(id,{name,original:sha(source),hash:sha(bytes),evidenceNow,requests,row});
        console.log(id,row.integrity,row.offlineVerification.time,revocationAtProof,revocationNow);
    }
    assert.equal(requests,0);
}finally {globalThis.fetch=original}

after(() => verify('timestamps', fixtures, out));
