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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { authorOcrSample, ocrSampleName } from './support/ocr-sample.mjs';
import { engine, fixtures, out, parse, sample, sha, verifier } from './support/runtime.mjs';
import { canvas, environmentBonds, raster } from './support/raster.mjs';

const {createPdf2DocumentSession}=await engine('editing/pdfDocumentSession');
const {createPdfContentRedactedCopy,createPdfTextRedactedCopy,pdfTextRedactionOptions,planPdfContentRedaction}=
  await engine('editing/pdfRedactedCopy');
const {createPdfCleanCopy,pdfCleanCopyOptions}=await engine('editing/pdfCleanCopy');
const {readPdfAstContentStream}=await engine('document/pdfDocumentAst');
const {createPdfPreviewDocumentSourceFromAst}=await engine('pdfEngine');

function open(name, source = sample(name)){
  return {name,source,ast:parse(source),original:sha(sample(name)),input:sha(source)};
}

function reopen(snapshot,name,result){
  const path=join(out,name);
  writeFileSync(path,result.bytes);
  const session=createPdf2DocumentSession(name,readFileSync(path),{environmentBonds});
  try{
    const reopened=session.ast();
    assert.equal(reopened.model.xref.revisions.length,1);
    assert.equal(reopened.pages.length,snapshot.ast.pages.length);
    assert.equal(sha(sample(snapshot.name)),snapshot.original);
    assert.equal(sha(snapshot.source),snapshot.input);
  }finally{session.close()}
}

function redact(source,name,indices,textOnly,bytes){
  const snapshot=open(source,bytes);
  const {marks}=pdfTextRedactionOptions(snapshot.ast.model);
  const request={markIds:indices?indices.map(index=>marks[index].id):marks.map(mark=>mark.id)};
  const result=textOnly?createPdfTextRedactedCopy(snapshot.ast,request,environmentBonds):
    createPdfContentRedactedCopy(snapshot.ast,request,environmentBonds,canvas);
  reopen(snapshot,name,result);
  return result;
}

function textOperations(ast) {
  const raw=ast.pages[0].dict.entries.Contents;
  const resolved=ast.model.resolve(raw);
  const streams=Array.isArray(resolved)?resolved:[raw];
  return streams.flatMap(ref=>readPdfAstContentStream(ast,ref)?.nodes ?? [])
    .filter(node=>['Tj','TJ',"'",'"'].includes(node.operator))
    .flatMap(node=>node.operands.flat().filter(operand=>typeof operand==='string')).join(' ');
}
async function paintVersion(file,ast,stem){
  const reader=createPdfPreviewDocumentSourceFromAst(file,ast,{environmentBonds});
  const snapshot=await reader.createPreviewSnapshot(undefined,{pageLimit:1});
  assert.equal(snapshot.astRevision.revision,ast.revision);
  const png=await raster(file,ast,1,1);
  writeFileSync(join(out,stem+'.png'),png);
  return png;
}

test('PDF text-only redaction rejects unverified OCR streams without changing the source', () => {
  const snapshot = open(ocrSampleName);
  const {marks} = pdfTextRedactionOptions(snapshot.ast.model);
  const markIds = marks.slice(0,4).map(mark => mark.id);
  assert.equal(markIds.length,4);
  assert.throws(() => createPdfTextRedactedCopy(snapshot.ast,{markIds},environmentBonds),
    /cannot be safely removed as text/u);
  assert.equal(sha(snapshot.source),snapshot.input);
  assert.equal(sha(sample(snapshot.name)),snapshot.original);
});

test('PDF-E520 PDF-R416 PDF-V021/022/023/024 PDF-E226/227/228/229/230 inspect pending and saved redactions and retained attachments',async()=>{
  const text=redact('pdf-26-native-removal-and-revisions.pdf','selected-text.pdf',[0,1],true);
  const ocrSource = authorOcrSample(sample(ocrSampleName));
  writeFileSync(join(out,'source-ocr.pdf'),ocrSource);
  const ocr=redact(ocrSampleName,'selected-ocr.pdf',[0,1,2,3],true,ocrSource);
  const vector=redact('pdf-28-native-path-difference.pdf','selected-paths.pdf',[0,1,3,4],false);
  const curved=redact('pdf-28-native-path-difference.pdf','curved-paths.pdf',[5,6,7,8,9],false);
  const bitmaps=redact('pdf-29-shared-image-and-soft-mask.pdf','selected-shared-images.pdf',undefined,false);
  const packed=redact('comparison-29-shared-form-jpeg-and-packed-samples.pdf','selected-packed.pdf',undefined,false);
  assert.deepEqual([text.glyphs,ocr.glyphs,ocr.ocrBlocks,vector.paths,curved.paths,bitmaps.images,bitmaps.imageMasks,packed.images],[31,31,2,4,7,2,1,4]);

  const revision=open('pdf-26-native-removal-and-revisions.pdf');
  const originalAst=revision.ast;
  const textMarkIds=pdfTextRedactionOptions(originalAst.model).marks.slice(0,2).map(mark=>mark.id);
  const plan=planPdfContentRedaction(originalAst,{markIds:textMarkIds},environmentBonds);
  assert.ok(plan.report.glyphs>0);
  assert.equal(plan.ast.documentId,originalAst.documentId);
  assert.notEqual(plan.ast.revision,originalAst.revision);

  assert.match(textOperations(originalAst),/SECRET MID-26/u);
  assert.doesNotMatch(textOperations(plan.ast),/SECRET MID-26|ARRAY SENSITIVE-26/u);
  assert.match(textOperations(plan.ast),/LEFT SURVIVES/u);
  assert.equal(sha(sample(revision.name)),sha(revision.source));

  const originalPicture=await paintVersion(revision.name,originalAst,'current-ast-before-redaction');
  const pendingPicture=await paintVersion(revision.name,plan.ast,'current-ast-pending-redaction');
  assert.notDeepEqual(pendingPicture,originalPicture);
  const redactedFile=join(out,'selected-text.pdf');
  const redactedAst=parse(readFileSync(redactedFile));
  assert.doesNotMatch(textOperations(redactedAst),/SECRET MID-26|ARRAY SENSITIVE-26/u);
  assert.deepEqual(await paintVersion(redactedFile,redactedAst,'current-ast-reopened-redaction'),pendingPicture);
  const options=pdfCleanCopyOptions(originalAst);
  const attachment=options.attachments.find(item=>item.names.includes('inspection-private.txt'));
  assert.ok(attachment);
  assert.ok(options.revisions>1);
  const clean=createPdfCleanCopy(originalAst,{metadataKeys:['PrivateMemo'],xmp:true,attachmentIds:[attachment.id]});
  assert.deepEqual([clean.removedMetadata,clean.removedAttachments],[2,1]);
  reopen(revision,'selective-clean-copy.pdf',clean);

  const script=fileURLToPath(new URL('./support/redacted-content.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,out],{stdio:'inherit',timeout:90000});
});
