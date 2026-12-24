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
import { execFileSync, spawn } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { canvas as surfaceKit } from './support/raster.mjs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as output, sha as digest, verifier } from './support/runtime.mjs';
import { original as registered, archive } from './support/arlington-fixtures.mjs';

const { createCanvas, DOMMatrix, Image } = surfaceKit;
const group = 'arlington-standard-aes128';
const { samples: manifest } = JSON.parse(registered(group,'manifest.json'));
const fixtures = archive(group, ...manifest.map(record => record.file));
const helper = fileURLToPath(new URL('./support/attachment-protection.py',import.meta.url));
const generated = join(output, 'generated');
const {create} = await installed('growth.document.pdf/dist/format.js');
const {parsePdfDocumentModel} = await engine('document/pdfDocumentModel');
const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
const owner = 'synthetic-survey-owner-96', reader = 'synthetic-survey-reader-96';
const appended = 'Owner recorded a new inspection';
const title = 'Protected survey ledger - updated';
const initialAttachment = 'Survey office records, pier seventeen.\n';
const revisedAttachment = 'Survey office records, pier seventeen; approved after inspection.\n';
const fixturesToCheck = [
  {file:'pdf17-standard-aes128-embedded-encrypted.pdf', attachmentFilter:'StdCF'},
  {file:'pdf17-standard-aes128-embedded-identity.pdf', attachmentFilter:'Identity'},
];
const signal = new AbortController().signal;
const driver = create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
mkdirSync(output,{recursive:true});

const source = (id,bytes,password) => ({id,name:id+'.pdf',bytes,password,history:[],cursor:0,cleanCursor:0});
function run(binary,args) {
  return execFileSync(binary,args,{stdio:['ignore','pipe','pipe'],maxBuffer:12*1024*1024,timeout:30000});
}

function structure(bytes,attachmentFilter) {
  const model = parsePdfDocumentModel(bytes);
  const config = model.resolve(model.trailer.entries.Encrypt).entries;
  assert.equal(model.header.version,'1.7');
  assert.deepEqual([config.Filter.value,config.V,config.R,config.Length],['Standard',4,4,undefined]);
  assert.deepEqual([config.StmF.value,config.StrF.value,config.EFF.value],['StdCF','StdCF',attachmentFilter]);
  const filter = model.resolve(model.resolve(config.CF).entries.StdCF).entries;
  assert.deepEqual([filter.CFM.value,filter.Length,filter.AuthEvent.value],['AESV2',16,'DocOpen']);
  return {model,config};
}

function independent(path,password) {
  return JSON.parse(run(verifier,[helper,'inspect',path,password]));
}

function independentProtection(path,attachmentFilter) {
  for (const [password,role] of [[owner,'owner'],[reader,'user']]) {
    const encryption = run(qpdf,['--password='+password,'--show-encryption',path]).toString('utf8');
    assert.match(encryption,new RegExp('Supplied password is '+role+' password','u'));
    assert.match(encryption,/R = 4/u);
    assert.match(encryption,/stream encryption method: AESv2/iu);
    assert.match(encryption,attachmentFilter==='StdCF' ? /file encryption method: AESv2/iu : /file encryption method: none/iu);
    assert.match(encryption,/extract for any purpose: not allowed/u);
    const pages = run(qpdf,['--password='+password,'--show-pages',path]).toString('utf8');
    assert.equal([...pages.matchAll(/^page \d+:/gmu)].length,2);
    const streams = [...pages.matchAll(/^    (\d+) (\d+) R$/gmu)];
    assert.ok(streams.length>=2);
    const firstStream = run(qpdf,['--password='+password,`--show-object=${streams[0][1]},${streams[0][2]}`,'--filtered-stream-data',path]);
    assert.ok(firstStream.includes(Buffer.from('Pier survey ledger 1 of 2')));
  }
}

async function rasters(id,path) {
  const records = [];
  for (const page of [1,2]) {
    const echo = Buffer.from((await driver.render(id,page,signal)).bytes);
    const poppler = run(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-opw',owner,'-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',path]);
    assert.ok(echo.length>2700 && poppler.length>2700);
    writeFileSync(join(output,`${id}-echo-${page}.png`),echo);
    writeFileSync(join(output,`${id}-poppler-${page}.png`),poppler);
    records.push({page,echo:digest(echo),poppler:digest(poppler)});
  }
  return records;
}

async function check({file,attachmentFilter}) {
  const path = join(fixtures,file);
  const bytes = readFileSync(path);
  const hash = digest(bytes);
  assert.equal(manifest.find(entry=>entry.file===file)?.sha256,hash);
  const before = structure(bytes,attachmentFilter);
  const publicAttachment = attachmentFilter === 'Identity';
  assert.equal(bytes.includes(Buffer.from(initialAttachment)),publicAttachment);
  const stem = basename(file,'.pdf');
  const ownerId = stem+'-owner', readerId = stem+'-reader';
  await assert.rejects(driver.open(source(stem+'-locked',bytes)),{code:'pdf-password-required'});
  await assert.rejects(driver.open(source(stem+'-wrong',bytes,'wrong-synthetic-password')),{code:'pdf-password-required'});
  await driver.open(source(readerId,bytes,reader));
  const denied = await driver.project(readerId,{view:'security'});
  assert.deepEqual([denied.writable,denied.access.authenticatedAs,denied.access.copy,denied.access.modify,denied.access.print],
    [undefined,'user',false,false,false]);
  assert.throws(()=>driver.editable(readerId),/仅可预览/u);
  await assert.rejects(driver.project(readerId,{view:'text'}),/不允许复制/u);
  await assert.rejects(driver.project(readerId,{page:1,print:true}),/不允许打印/u);
  const readerPage = await driver.project(readerId,{page:1});
  assert.deepEqual(readerPage.pages[0].textItems,[]);
  await assert.rejects(driver.asset(readerId,readerPage.attachments[0].resourceId),/不允许导出/u);
  assert.ok((await driver.render(readerId,1,signal)).bytes.length>2700);
  driver.close(readerId);

  await driver.open(source(ownerId,bytes,owner));
  assert.deepEqual(Buffer.from(await driver.serialize(ownerId,true)),bytes);
  const owned = await driver.project(ownerId,{view:'security'});
  assert.deepEqual([owned.writable,owned.access.authenticatedAs,owned.access.method,owned.access.keyLengthBits],
    [true,'owner','AESV2',128]);
  const preview = await driver.project(ownerId,{page:1});
  assert.equal(preview.pdfWritableProtected,true);
  const attachment = preview.attachments[0];
  assert.equal(Buffer.from((await driver.asset(ownerId,attachment.resourceId)).bytes).toString('utf8'),initialAttachment);
  const originalRaster = await rasters(ownerId,path);
  independentProtection(path,attachmentFilter);
  const externallyReadOriginal = independent(path,owner);
  assert.deepEqual([externallyReadOriginal.role,externallyReadOriginal.version,externallyReadOriginal.attachment],
    ['OWNER_PASSWORD','%PDF-1.7',initialAttachment]);
  driver.apply(ownerId,{operation:'setMetadata',values:{Title:title}});
  driver.apply(ownerId,{operation:'appendText',pageNumber:1,fontSize:13,x:42,y:73,text:appended});
  driver.apply(ownerId,{operation:'updateAttachment',attachmentId:attachment.id,description:'Approved pier survey record',
    dataBase64:Buffer.from(revisedAttachment).toString('base64')});
  const edited = Buffer.from(await driver.serialize(ownerId,false));
  assert.deepEqual(edited.subarray(0,bytes.length),bytes);
  assert.ok(!edited.includes(Buffer.from(appended)) && !edited.includes(Buffer.from(title)));
  assert.equal(edited.includes(Buffer.from(revisedAttachment)),publicAttachment);
  const destination = join(output,stem+'-native-reopened.pdf');
  writeFileSync(destination,edited);
  const after = structure(edited,attachmentFilter);
  assert.deepEqual(after.config,before.config);
  assert.deepEqual(after.model.trailer.entries.Encrypt,before.model.trailer.entries.Encrypt);
  assert.equal(after.model.xref.revisions.length,before.model.xref.revisions.length+1);
  assert.equal(after.model.security.fileIds[0],before.model.security.fileIds[0]);
  assert.notEqual(after.model.security.fileIds[1],before.model.security.fileIds[1]);
  independentProtection(destination,attachmentFilter);
  const externallyReadEdited = independent(destination,owner);
  assert.deepEqual([externallyReadEdited.role,externallyReadEdited.version,externallyReadEdited.title,externallyReadEdited.attachment],
    ['OWNER_PASSWORD','%PDF-1.7',title,revisedAttachment]);
  assert.deepEqual(independent(destination,reader),{...externallyReadEdited,role:'USER_PASSWORD'});
  assert.deepEqual(independent(destination,'wrong-synthetic-password'),{role:'NOT_DECRYPTED'});
  assert.ok(externallyReadEdited.pages[0].includes(appended));
  assert.equal(externallyReadEdited.pages[1],externallyReadOriginal.pages[1]);
  const reopenedId = stem+'-reopened';
  await driver.open(source(reopenedId,readFileSync(destination),owner));
  assert.deepEqual(await driver.project(reopenedId,{view:'security'}),owned);
  const reopened = await driver.project(reopenedId,{page:1});
  assert.ok(reopened.pages[0].textItems.some(item=>item.text===appended));
  assert.equal(Buffer.from((await driver.asset(reopenedId,reopened.attachments[0].resourceId)).bytes).toString('utf8'),revisedAttachment);
  const reopenedRaster = await rasters(reopenedId,destination);
  assert.notEqual(reopenedRaster[0].echo,originalRaster[0].echo);
  assert.notEqual(reopenedRaster[0].poppler,originalRaster[0].poppler);
  assert.deepEqual(reopenedRaster[1],originalRaster[1]);
  await driver.open(source(readerId,edited,reader));
  assert.deepEqual(await driver.project(readerId,{view:'security'}),denied);
  assert.throws(()=>driver.editable(readerId),/仅可预览/u);
  driver.close(readerId);
  driver.close(ownerId);
  driver.close(reopenedId);
  return {source:path,sourceSha256:hash,reopened:destination,reopenedSha256:digest(edited),version:'1.7',pages:2,
    status:'verified',attachmentFilter,originalRaster,reopenedRaster};
}

try {
  run(verifier,[helper,'generate',generated]);
  for (const {file,attachmentFilter} of fixturesToCheck) {
    const path=join(generated,file);
    structure(readFileSync(path),attachmentFilter);
    independentProtection(path,attachmentFilter);
    assert.equal(independent(path,owner).attachment,initialAttachment);
  }
  const results = [];
  for (const fixture of fixturesToCheck) results.push(await check(fixture));
  const treeLock = buildId();
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,verified:results.length,
    unverified:0},results},null,2)+'\n');
  console.log('Verified PDF 1.7 Standard AES-128 owner edits with encrypted and Identity embedded-file filters.');
} finally { await driver.release(); }
