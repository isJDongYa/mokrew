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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { packageFile } from '../document-check.mjs';
import { engine, out, parse, sample, sha, save } from './support/runtime.mjs';
import { witness } from './support/standard-sources.mjs';
import { withTimestampFixture } from './support/timestamp-fixture.mjs';

const { version } = JSON.parse(readFileSync(packageFile('growth.document.pdf/package.json')));
const {inspectPdfSignatures}=await engine('document/pdfSignatureInspection');
const {canAppendPdfDocumentTimestamp,appendPdfDocumentTimestamp}=await engine('editing/pdfDocumentTimestamp');

// PDF-K-189 append an explicit local RFC 3161 timestamp and preserve the DSS, VRI and protected prefix.
await withTimestampFixture(async ({directory:dir,root:local,run:command,localService})=>{
  const original=witness('F008');
  const anchors=[String(sample('arlington-archive-timestamps/fixture-archive-root.pem')),String(readFileSync(local))];
  const endpoint='https://127.0.0.1/explicit-local-test';
  const { request, claims }=localService(endpoint);
  const loads=[];
  const reply=(url,options)=>{
    loads.push(Buffer.byteLength(options.body));
    return request(url,options);
  };
  const verify=bytes=>inspectPdfSignatures(parse(bytes).model,{trustAnchors:anchors});
  const before=await verify(original);
  assert.equal(before.entries[0].validationIndexTimestamp.status,'trusted');
  assert.equal(before.entries[0].offlineVerification.time,'validation-index');
  assert.equal(before.entries[1].timestamp.status,'trusted');
  assert.equal(canAppendPdfDocumentTimestamp(original),true);
  const cancelled=AbortSignal.abort();
  await assert.rejects(appendPdfDocumentTimestamp(original,endpoint,reply,version,cancelled),{name:'AbortError'});
  assert.equal(loads.length,0);
  const bytes=Buffer.from(await appendPdfDocumentTimestamp(original,endpoint,reply,version));
  assert.equal(loads.length,1);
  assert.equal(claims.length,1);
  const dest=join(out,'archive.pdf');
  writeFileSync(dest,bytes,{flag:'wx'});
  const reopened=readFileSync(dest),after=await verify(reopened);
  assert.deepEqual(original,reopened.subarray(0,original.length));
  assert.deepEqual(after.validationStore,before.validationStore);
  assert.equal(after.entries.length,3);
  assert.equal(after.entries[0].offlineVerification.time,'validation-index');
  assert.equal(after.entries[0].validationIndexTimestamp.status,'trusted');
  assert.ok(after.entries.every(item=>item.integrity==='valid'));
  assert.equal(after.entries[1].timestamp.status,'trusted');
  const added=after.entries[2];
  assert.equal(added.timestamp.status,'trusted');
  const [zero,stop,start,length]=added.byteRange;
  assert.equal(zero,0);
  assert.equal(start+length,reopened.length);
  const {derContents}=await engine('document/pdfSignatureAsn1');
  const token=derContents(Buffer.from(reopened.toString('ascii',stop+1,start-1),'hex'));
  writeFileSync(join(dir,'token.der'),token);
  writeFileSync(join(dir,'signed.bin'),Buffer.concat([reopened.subarray(0,stop),reopened.subarray(start)]));
  const verified=String(command('ts','-verify','-token_in','-in','token.der','-CAfile',local,'-data','signed.bin'));
  assert.match(verified,/Verification: OK/);
  save('archive',{source:sha(original),reopened:sha(reopened),loads,claims,verified,byteRange:added.byteRange,
    entries:after.entries.map(item=>({integrity:item.integrity,time:item.offlineVerification,revision:item.revision})),
    counts:after.validationStore.counts});
});
