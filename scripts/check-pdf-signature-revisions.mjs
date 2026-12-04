import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const fixtureRoot = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-syntax-dev/stage75-signatures');
const engine = resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = file => import(pathToFileURL(join(engine,file)).href);
const { parsePdfDocumentModel } = await load('document/pdfDocumentModel.js');
const { readPdfDocumentModel } = await load('pdfEngine.js');
const { inspectPdfSignatures,openPdfSignedRevision } = await load('document/pdfSignatureInspection.js');
const { pdfSignatureCoverage } = await load('document/pdfSignatureCoverage.js');
const { derContents } = await load('document/pdfSignatureAsn1.js');
const { createPdf2DocumentSession,previewPdfDocumentCommand } = await load('editing/pdfDocumentSession.js');
const { createPdfIncrementalUpdate } = await load('document/pdfIncrementalUpdate.js');
const { pdfSigningTargets } = await load('editing/pdfSigning.js');
const { loadProtectedPdfForReading } = await load('document/pdfDocumentAccess.js');
const read = file => readFileSync(join(fixtureRoot,file));
const trustPath = process.env.MOKREW_TEST_PDF_CERTIFICATE_ROOT ?? join(fixtureRoot,'test-30-signature-root.pem');
const roots = [readFileSync(trustPath,'utf8')];
const trust = {trustAnchors:roots,includeValidationEvidence:false};
const subject = 'comparison-30-certified-and-approved.pdf';
mkdirSync(output,{recursive:true});

function externalCms(file,model,row,label,expect=true) {
  const bytes = model.originalBytes;
  const coverage = pdfSignatureCoverage(model,row.reference,row.byteRange);
  assert.ok(coverage);
  const c = coverage.byteRange;
  const payload = Buffer.concat([bytes.subarray(0,c[1]),bytes.subarray(c[2],coverage.end)]);
  const der = derContents(coverage.contents);
  assert.ok(der?.length);
  const dataPath = join(output,'cms-'+label+'.bytes');
  const cmsPath = join(output,'cms-'+label+'.der');
  const verifiedPath = join(output,'cms-'+label+'-verified.bytes');
  writeFileSync(dataPath,payload);
  writeFileSync(cmsPath,der);
  const verify = () => execFileSync(process.env.MOKREW_TEST_OPENSSL ?? '/opt/homebrew/bin/openssl',
    ['cms','-verify','-binary','-inform','DER','-in',cmsPath,'-content',dataPath,'-CAfile',trustPath,'-purpose','any','-out',verifiedPath],{stdio:'pipe'});
  if (expect) {
    verify();
    assert.deepEqual(readFileSync(verifiedPath),payload);
  } else assert.throws(verify,/verification failure|content verify error/iu);
  return {coverage,payload};
}

function plot(input,name) {
  const prefix = join(output,name);
  execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-f','1','-singlefile','-r','80','-png',input,prefix]);
  return readFileSync(prefix+'.png');
}

test('PDF-V012 verifies wrong and correct passwords for both legacy AES and authenticated GCM samples',async()=>{
  for (const [name,password] of [
    ['pdf-34-calibration-packet-protection.pdf','synthetic-reader-34'],
    ['comparison-38-aes-gcm-with-pdf-mac.pdf','synthetic-mac-software-proof-38'],
  ]) {
    const bytes=read(name);
    assert.throws(()=>loadProtectedPdfForReading(bytes),{code:'pdf-password-required'});
    for (let attempt=0; attempt<2; attempt++)
      assert.throws(()=>loadProtectedPdfForReading(bytes,'incorrect-credential-'+attempt),{code:'pdf-password-required'});
    const model=loadProtectedPdfForReading(bytes,password);
    assert.ok((await readPdfDocumentModel(name,model)).pages[0].renderOps.length>0);
    assert.deepEqual(read(name),bytes);
  }
});

test('PDF-V013 validates the actual signed ByteRange with local trust and independent OpenSSL',async()=>{
  const source = read(subject);
  const model = parsePdfDocumentModel(source);
  const results = await inspectPdfSignatures(model,trust);
  const [,approval] = results.entries;
  assert.equal(approval.integrity,'valid');
  assert.equal(approval.trust,'trusted');
  const signed = externalCms(subject,model,approval,'native-approved');
  assert.equal(signed.coverage.end,source.length);
  assert.equal(signed.payload.length,approval.byteRange[1]+approval.byteRange[3]);
  assert.equal(source[signed.coverage.byteRange[1]],0x3c);
  assert.equal(source[signed.coverage.byteRange[2]-1],0x3e);
  const changedFile='comparison-30-modified-signed-bytes.pdf';
  const changed = parsePdfDocumentModel(read(changedFile));
  const modified = (await inspectPdfSignatures(changed,trust)).entries[1];
  assert.equal(modified.rangeStatus,'covered');
  assert.equal(modified.integrity,'invalid');
  externalCms(changedFile,changed,modified,'covered-but-modified',false);
  const gap = await inspectPdfSignatures(parsePdfDocumentModel(read('comparison-30-extra-gap-with-valid-cms.pdf')),trust);
  assert.equal(gap.entries[0].rangeStatus,'invalid');
  assert.deepEqual(read(subject),source);
});

test('PDF-V015 rejects native editing and new signatures on a P=1 certified file while keeping it readable',async()=>{
  const file='comparison-30-certified-no-changes.pdf';
  const bytes=read(file), model=parsePdfDocumentModel(bytes);
  const {entries}=await inspectPdfSignatures(model,trust);
  assert.deepEqual([entries[0].integrity,entries[0].trust,entries[0].permission],['valid','trusted',1]);
  assert.ok((await readPdfDocumentModel(file,model)).pages[0].renderOps.length>0);
  assert.throws(()=>createPdf2DocumentSession(file,bytes),/Signed PDF editing is blocked/u);
  const targets=await pdfSigningTargets(bytes);
  assert.equal(targets.canCertify,false);
  assert.equal(targets.fields.length,0);
  assert.deepEqual(read(file),bytes);
  externalCms(file,model,entries[0],'no-changes');
});

test('PDF-V016 reads the exact detached signed historical revision separately and renders it independently',async()=>{
  const bytes=read(subject), model=parsePdfDocumentModel(bytes);
  const {entries}=await inspectPdfSignatures(model,trust);
  assert.deepEqual(entries.map(item=>[item.revision,item.laterRevisions,item.integrity]),[[2,1,'valid'],[3,0,'valid']]);
  const path=join(output,'signed-revision-2.pdf');
  const {coverage}=externalCms(subject,model,entries[0],'history-2');
  const recovered=bytes.subarray(0,coverage.end);
  const independentlyAuthored=read('comparison-30-certified-first-revision.pdf');
  assert.deepEqual(recovered,independentlyAuthored);
  assert.deepEqual(read(subject),bytes);
  writeFileSync(path,recovered);
  const opened=parsePdfDocumentModel(readFileSync(path));
  assert.equal(opened.xref.revisions.length,2);
  assert.ok((await readPdfDocumentModel(path,opened)).pages[0].renderOps.length>0);
  const first=await inspectPdfSignatures(opened,trust);
  assert.deepEqual(first.entries.map(item=>[item.integrity,item.trust]),[['valid','trusted'],['unsigned',undefined]]);
  assert.deepEqual(plot(path,'revision-2-render'),plot(join(fixtureRoot,'comparison-30-certified-first-revision.pdf'),'reference-2-render'));
  const reopened=readFileSync(path);
  assert.throws(()=>createPdf2DocumentSession(path,reopened),/Signed PDF editing is blocked/u);
  assert.equal(createHash('sha256').update(reopened).digest('hex'),createHash('sha256').update(independentlyAuthored).digest('hex'));
});

test('PDF-R080 opens verified history without exposing a later visible annotation',async()=>{
  const name='comparison-38-certified-with-later-annotation.pdf';
  const original='comparison-30-cades-and-field-lock.pdf';
  const latest=read(name), earlier=read(original);
  const model=parsePdfDocumentModel(latest);
  const {entries}=await inspectPdfSignatures(model,trust);
  const [signed]=entries;
  assert.deepEqual([signed.integrity,signed.permission,signed.laterRevisions],['valid',3,1]);
  assert.match(JSON.stringify((await readPdfDocumentModel(name,model)).pages[0].annotations),/FOLLOW-UP ANNOTATION/u);
  const selected=await openPdfSignedRevision(model,signed.reference,signed.revision);
  assert.deepEqual(selected.model.originalBytes,earlier);
  assert.equal(selected.model.getPages().length,2);
  assert.doesNotMatch(JSON.stringify((await readPdfDocumentModel(name,selected.model)).pages[0].annotations),/FOLLOW-UP ANNOTATION/u);
  await assert.rejects(openPdfSignedRevision(model,signed.reference,signed.revision+1),/could not be verified/u);
  const altered=parsePdfDocumentModel(read('comparison-30-modified-signed-bytes.pdf'));
  const [old]= (await inspectPdfSignatures(altered,trust)).entries;
  await assert.rejects(openPdfSignedRevision(altered,old.reference,old.revision),/could not be verified/u);
  const detached=join(output,'certification-p3-historical.pdf');
  writeFileSync(detached,selected.model.originalBytes);
  assert.deepEqual(plot(detached,'certification-p3-historical'),plot(join(fixtureRoot,original),'certification-p3-original'));
  assert.notDeepEqual(plot(join(fixtureRoot,name),'certification-p3-current'),plot(detached,'certification-p3-comparison'));

  const structures=[...model.objects.entries()].filter(([key,row])=>{
    const previous=selected.model.objectSources.get(key);
    return !previous || model.objectSources.get(key).offset!==previous.offset;
  });
  assert.deepEqual(structures.map(([,row])=>[row.value.kind,row.value.entries?.Subtype?.value]),[
    ['dict',undefined],['dict','FreeText'],['stream',undefined],
  ]);
  const oldPage=selected.model.getPages()[0].dict.entries;
  const {Annots,...latestPage}=model.getPages()[0].dict.entries;
  const {Annots:originalAnnots,...unchanged}=oldPage;
  assert.deepEqual(latestPage,unchanged);
  assert.equal(model.resolve(Annots).length,(selected.model.resolve(originalAnnots)?.length ?? 0)+1);
  assert.deepEqual(read(name),latest);
});

test('PDF-V014 distinguishes permitted annotations from disallowed page changes under the same valid P=3 certificate',async()=>{
  const positive='comparison-38-certified-with-later-annotation.pdf';
  const negative='comparison-38-certified-with-later-page-content.pdf';
  const original=read('comparison-30-cades-and-field-lock.pdf');
  const inherited=parsePdfDocumentModel(original);
  for (const [name,status] of [[positive,'permitted-annotations'],[negative,'forbidden-page-content']]) {
    const bytes=read(name), model=parsePdfDocumentModel(bytes);
    const [certificate]=(await inspectPdfSignatures(model,trust)).entries;
    assert.deepEqual([certificate.integrity,certificate.trust,certificate.permission],['valid','trusted',3]);
    assert.equal(certificate.changeScope.status,status);
    assert.deepEqual(certificate.changeScope.pages,[1]);
    const {coverage}=externalCms(name,model,certificate,status);
    assert.deepEqual(bytes.subarray(0,coverage.end),original);
    const latest=await readPdfDocumentModel(name,model);
    assert.match(JSON.stringify(latest.pages[0]),status==='permitted-annotations' ? /FOLLOW-UP ANNOTATION/u : /NON-COMPLIANT PAGE CONTENT/u);
    const saved=join(output,'reopened-'+name);
    writeFileSync(saved,model.originalBytes);
    const reopened=parsePdfDocumentModel(readFileSync(saved));
    assert.equal((await inspectPdfSignatures(reopened,trust)).entries[0].changeScope.status,status);
    assert.deepEqual(plot(saved,status+'-after-reopen'),plot(join(fixtureRoot,name),status+'-sample'));
    assert.deepEqual(read(name),bytes);
  }

  const modified=parsePdfDocumentModel(read(negative));
  const originalPage=inherited.getPages()[0];
  const later=createPdfIncrementalUpdate(modified,{objects:[{ref:originalPage.pageRef,value:originalPage.dict}]});
  const latestPath=join(output,'p3-page-change-later-reverted.pdf');
  writeFileSync(latestPath,later);
  const reverted=parsePdfDocumentModel(readFileSync(latestPath));
  const [row]=(await inspectPdfSignatures(reverted,trust)).entries;
  assert.equal(row.laterRevisions,2);
  assert.equal(row.changeScope.status,'forbidden-page-content','Analyze the intermediate revision even when a newer page no longer displays the change');
  assert.deepEqual(plot(latestPath,'p3-page-change-reverted'),plot(join(fixtureRoot,'comparison-30-cades-and-field-lock.pdf'),'p3-unchanged-original'));
});
