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
import { engine, parse, sample, save, setup, sha } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
const {inspectPdfSignatures}=await engine('document/pdfSignatureInspection');
const inspect=(name,options)=>inspectPdfSignatures(parse(sample(name)).model,options);
const originals=['comparison-30-certified-and-approved.pdf','comparison-30-modified-signed-bytes.pdf'];
const trustAnchors=[String(sample('test-30-signature-root.pem'))];
const evidenceNow=new Date('2026-12-01T23:10:00Z');
const expectations=[
  ['pdf-33-offline-signature-validation.pdf','applicable','signature','good','good'],
  ['comparison-33-marked-revocation-proof.pdf','revoked-at-proof','signature','revoked','revoked'],
  ['comparison-33-revoked-after-verified-time.pdf','applicable','signature','good','revoked'],
  ['comparison-33-nonmatching-validation-time.pdf','insufficient','signature','unavailable-date','good'],
  ['comparison-33-no-verified-time.pdf','missing-trusted-time','missing','unknown','unknown'],
  ['comparison-33-forged-status-proof.pdf','insufficient','signature','unauthenticated','unauthenticated'],
  ['comparison-33-document-timestamp-archived-proof.pdf','applicable','document','good','good'],
  ['comparison-33-authorized-delegated-ocsp.pdf','applicable','document','good','good'],
  ['comparison-33-unauthorized-ocsp-signer.pdf','insufficient','document','unauthenticated','unauthenticated'],
];

test('PDF-K-188 offline inspection separates integrity, trust, time, validity and two revocation decisions',async()=>{
  const previous=globalThis.fetch;
  let requests=0;
  globalThis.fetch=()=>{requests++;throw new Error('Local evidence inspection attempted a network operation')};
  try {
    const result=[];
    const approved=(await inspect(originals[0],{trustAnchors})).entries[1];
    const untrusted=(await inspect(originals[0],{trustAnchors:[]})).entries[1];
    const changed=(await inspect(originals[1],{trustAnchors})).entries[1];
    assert.deepEqual([approved.integrity,approved.trust,untrusted.integrity,untrusted.trust,
      changed.integrity,changed.offlineVerification.time],['valid','trusted','valid','untrusted','invalid','unknown']);
    assert.equal(approved.offlineVerification.time,'missing');
    assert.equal(approved.offlineVerification.revocationNow,'unknown');
    assert.ok(approved.declaredDate);
    for(const [when,expected] of [['2025-01-01','not-yet-valid'],['2027-01-01','within-validity'],['2035-01-01','expired']]) {
      const row=(await inspect(originals[0],{trustAnchors,evidenceNow:new Date(when)})).entries[1];
      assert.equal(row.offlineVerification.certificateAtInspection,expected);
    }
    for(const [name,state,clock,at,now] of expectations){
      const first=(await inspect(name,{trustAnchors,evidenceNow})).entries[0];
      const evidence=first.offlineVerification;
      assert.deepEqual([first.integrity,first.validationEvidence.status,evidence.time,evidence.revocationAtProof,
        evidence.revocationNow],['valid',state,clock,at,now],name);
      result.push({name,sha256:sha(sample(name)),state,...evidence});
    }
    const withoutRoot=(await inspect(expectations[0][0],{trustAnchors:[],evidenceNow})).entries[0];
    assert.equal(withoutRoot.validationEvidence.status,'missing-trusted-time');
    assert.equal(withoutRoot.offlineVerification.revocationAtProof,'unknown');
    assert.equal(requests,0);
    save('offline',{approved,changed,untrusted,evidenceNow,requests,result});
  } finally {globalThis.fetch=previous}
});

test('PDF-K-188 session and saved document_read query only the original signed ranges in an authenticated AST',()=>setup(async ctx=>{
  const reports=[];
  for (const name of [originals[0],originals[1],expectations[4][0]]) {
    const path=join(ctx.project,name);
    writeFileSync(path,sample(name));
    const {id}=await ctx.send('document.open',{path,editor:true});
    const fromFile=(await ctx.tool('document_read',{path,pdf:{scope:'signatures'}})).content;
    const live=await ctx.query(id,'signatures',{limit:1});
    const all=[...live.items];
    let next=live.nextCursor;
    while(next){
      const part=await ctx.query(id,'signatures',{limit:1,cursor:next});
      assert.ok(part.items.length===1 && part.nextCursor!==next && all.length<live.total);
      all.push(...part.items);
      next=part.nextCursor;
    }
    assert.deepEqual(all,fromFile.items);
    const shown=(await ctx.send('document.preview',{id,view:'signatures'})).content;
    assert.deepEqual(JSON.parse(JSON.stringify(shown.entries)),fromFile.items);
    assert.equal(live.network,'offline');
    assert.equal(live.source.sha256,sha(sample(name)));
    assert.equal(live.source.hasSubsequentEdits,false);
    assert.equal(live.source.kind,'ast-base');
    assert.deepEqual(readFileSync(path),sample(name));
    await assert.rejects(ctx.query(id,'signatures',{page:1}),/按文档/);
    reports.push({name,source:live.source,status:fromFile.items.map(i=>[i.integrity,i.trust,i.offlineVerification])});
  }
  const {id}=await ctx.open('pdf-30-signature-fields-and-appearances.pdf');
  const original=await ctx.query(id,'signatures');
  const first=(await ctx.query(id,'text',{page:1})).items[0];
  const state=await ctx.send('document.status',{id});
  await ctx.send('document.pdfEdit',{id,revision:state.revision,
    edit:{operation:'replaceText',pageNumber:1,target:first.editTarget,text:'Instrument verification'}});
  const edited=await ctx.query(id,'signatures');
  assert.equal(edited.source.hasSubsequentEdits,true);
  assert.deepEqual(edited.items,original.items);
  assert.notEqual(original.snapshot,edited.snapshot);
  assert.ok(edited.items.every(row=>row.integrity==='unsigned'));
  save('agent-signatures',{reports,dirty:edited.source});
}));
