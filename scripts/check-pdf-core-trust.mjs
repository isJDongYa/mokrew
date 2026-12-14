import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {copyFileSync,mkdtempSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {engine,out,parse,sample,save,setup,sha} from './pdf-core-runtime.mjs';
const {inspectPdfSignatures}=await engine('document/pdfSignatureInspection');
const {canAppendPdfDocumentTimestamp,appendPdfDocumentTimestamp}=await engine('editing/pdfDocumentTimestamp');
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
    copyFileSync(join(process.argv[2],name),path);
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

test('PDF-K-189 explicit local RFC 3161 append preserves DSS, earlier document timestamp, VRI and protected prefix',async()=>{
  const name='arlington-archive-timestamps/pdf20-dss-vri-trusted-time.pdf';
  const original=sample(name),root=process.env.MOKREW_TEST_SIGNING_DIR;
  const dir=mkdtempSync(join(tmpdir(),'local-tsa-'));
  const command=(...args)=>execFileSync(process.env.MOKREW_TEST_OPENSSL??'openssl',args,{cwd:dir,stdio:'pipe'});
  const local=join(root,'test-root.pem');
  const anchors=[String(sample('arlington-archive-timestamps/fixture-archive-root.pem')),String(readFileSync(local))];
  const endpoint='https://127.0.0.1/explicit-local-test';
  const loads=[];
  const verify=bytes=>inspectPdfSignatures(parse(bytes).model,{trustAnchors:anchors});
  try {
    const before=await verify(original);
    assert.equal(before.entries[0].validationIndexTimestamp.status,'trusted');
    assert.equal(before.entries[0].offlineVerification.time,'validation-index');
    assert.equal(before.entries[1].timestamp.status,'trusted');
    assert.equal(canAppendPdfDocumentTimestamp(original),true);
    command('req','-new','-newkey','rsa:2048','-nodes','-keyout','tsa.key','-out','tsa.csr','-subj','/CN=Mokrew local test timestamp');
    writeFileSync(join(dir,'tsa.ext'),'basicConstraints=critical,CA:FALSE\nkeyUsage=critical,digitalSignature\nextendedKeyUsage=critical,timeStamping\n');
    command('x509','-req','-in','tsa.csr','-CA',local,'-CAkey',join(root,'test-root.key'),'-set_serial','0x0189','-days','1','-extfile','tsa.ext','-out','tsa.pem');
    writeFileSync(join(dir,'serial'),'01\n');
    writeFileSync(join(dir,'tsa.cnf'),'[tsa]\ndefault_tsa = test\n[test]\nserial = serial\nsigner_cert = tsa.pem\ncerts = '+local+
      '\nsigner_key = tsa.key\nsigner_digest = sha256\ndefault_policy = 1.3.6.1.4.1.55555.32.1\ndigests = sha256\ness_cert_id_alg = sha256\n');
    const reply=async (url,options)=>{
      assert.equal(url,endpoint);
      assert.equal(options.headers['content-type'],'application/timestamp-query');
      const bytes=Buffer.from(options.body);
      assert.ok(bytes.length<150);
      loads.push(bytes.length);
      writeFileSync(join(dir,'message.tsq'),bytes);
      return new Response(command('ts','-reply','-config','tsa.cnf','-queryfile','message.tsq'),{headers:{'content-type':'application/timestamp-reply'}});
    };
    const cancelled=AbortSignal.abort();
    await assert.rejects(appendPdfDocumentTimestamp(original,endpoint,reply,cancelled),{name:'AbortError'});
    assert.equal(loads.length,0);
    const bytes=Buffer.from(await appendPdfDocumentTimestamp(original,endpoint,reply));
    assert.equal(loads.length,1);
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
    save('archive',{source:sha(original),reopened:sha(reopened),loads,verified,byteRange:added.byteRange,
      entries:after.entries.map(item=>({integrity:item.integrity,time:item.offlineVerification,revision:item.revision})),
      counts:after.validationStore.counts});
  } finally {rmSync(dir,{recursive:true,force:true})}
});
