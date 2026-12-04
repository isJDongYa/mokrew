import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import * as fs from 'node:fs';
import { createRequire } from 'node:module';
import { basename, join, resolve } from 'node:path';
import { promisify } from 'node:util';
import { fileURLToPath, pathToFileURL } from 'node:url';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-redaction-verification');
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const moduleRequire=createRequire(join(runtime,'pdfEngine.js'));
const load=file=>import(pathToFileURL(join(runtime,file)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfContentRedactedCopy, createPdfTextRedactedCopy, pdfTextRedactionOptions}=await load('editing/pdfRedactedCopy.js');
const {createPdfCleanCopy,pdfCleanCopyOptions}=await load('editing/pdfCleanCopy.js');
const canvas=moduleRequire('@napi-rs/canvas');
const environment = {requireById: id=>({
  'mokrew.trait.environment.filesystem':fs,
  'mokrew.trait.environment.module':{createRequire},
})[id]};
mkdirSync(output,{recursive:true});

function open(name) {
  const path=join(fixtures,name);
  const source=readFileSync(path);
  return { path, source, model:parsePdfDocumentModel(source) };
}
function reopen(snapshot,name,result) {
  const outputFile=join(output,name);
  writeFileSync(outputFile,result.bytes);
  const reopened=createPdf2DocumentSession(basename(outputFile),readFileSync(outputFile),{environmentBonds:environment}).ast().model;
  assert.equal(reopened.xref.revisions.length,1);
  assert.equal(reopened.getPages().length,snapshot.model.getPages().length);
  assert.deepEqual(readFileSync(snapshot.path),snapshot.source);
  return reopened;
}
function redact(source,name,indices,textOnly) {
  const snapshot=open(source);
  const {marks}=pdfTextRedactionOptions(snapshot.model);
  const request={markIds:(indices ?? marks.map((_mark,index)=>index)).map(index=>marks[index].id)};
  const result=(textOnly ? createPdfTextRedactedCopy : createPdfContentRedactedCopy)(snapshot.model,request,environment,canvas);
  reopen(snapshot,name,result);
  return result;
}

const text=redact('pdf-26-native-removal-and-revisions.pdf','selected-text.pdf',[0,1],true);
const ocr=redact('pdf-27-rotated-text-and-native-ocr-redaction.pdf','selected-ocr.pdf',[0,1,2,3],true);
const vector=redact('pdf-28-native-path-difference.pdf','selected-paths.pdf',[0,1,3,4],false);
const curved=redact('pdf-28-native-path-difference.pdf','curved-paths.pdf',[5,6,7,8,9],false);
const bitmaps=redact('pdf-29-shared-image-and-soft-mask.pdf','selected-shared-images.pdf',undefined,false);
const packed=redact('comparison-29-shared-form-jpeg-and-packed-samples.pdf','selected-packed.pdf',undefined,false);
assert.deepEqual([text.glyphs,ocr.glyphs,ocr.ocrBlocks,vector.paths,curved.paths,bitmaps.images,bitmaps.imageMasks,packed.images],[31,31,2,4,7,2,1,4]);

const revision=open('pdf-26-native-removal-and-revisions.pdf');
const options=pdfCleanCopyOptions(revision.model);
const attachment=options.attachments.find(item=>item.names.includes('inspection-private.txt'));
assert.ok(attachment);
assert.ok(options.revisions>1);
const clean=createPdfCleanCopy(revision.model,{metadataKeys:['PrivateMemo'],xmp:true,attachmentIds:[attachment.id]});
assert.deepEqual([clean.removedMetadata,clean.removedAttachments],[2,1]);
reopen(revision,'selective-clean-copy.pdf',clean);

const python=process.env.MOKREW_PDF_VERIFY_PYTHON ?? 'python3';
const witness=fileURLToPath(new URL('./check-pdf-redaction-independent.py',import.meta.url));
const result=await promisify(execFile)(python,[witness,fixtures,output],{maxBuffer:16*1024*1024});
process.stdout.write(result.stdout);
if (result.stderr) process.stderr.write(result.stderr);
