import assert from 'node:assert/strict';
import { spawn, execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const [fixturePath, outputPath] = process.argv.slice(2);
assert.ok(fixturePath && outputPath, 'Provide the fixture folder and output folder.');
const fixtures = resolve(fixturePath);
const output = resolve(outputPath);
const certificateDir = resolve(process.env.MOKREW_PDF_RECIPIENT_FIXTURES ?? join(fixtures, '../certificate-85'));
const python = process.env.MOKREW_PDF_PYTHON ?? 'python3';
const helper = join(dirname(fileURLToPath(import.meta.url)), 'pdf-public-key-fixtures.py');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packageDirectory = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist');
const importFrom = path => import(pathToFileURL(join(packageDirectory, path)).href);
const { create } = await importFrom('format.js');
const { parsePdfDocumentModel } = await importFrom('engine/pdfRuntime/document/pdfDocumentModel.js');
const { protectPdfCertificates } = await importFrom('engine/pdfRuntime/document/pdfPublicKeyProtection.js');
const driver = create({context:async()=>({createCanvas,DOMMatrix,Image})}, {existsSync,readFileSync}, {spawn});
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const password = 'synthetic-only-85';
const appended = 'Revision posted by authorized recipient';
const replaced = 'Independent certificate check';
const publicLabel = 'Public layout note';
const sourceNames = ['pdf17-certificate-aes128-harbor.pdf', 'pdf17-certificate-aes128-harbor-le.pdf', 'pdf20-certificate-aes256-harbor.pdf'];
const fixtureManifest = join(fixtures,'manifest.json');
const frozenFixtures = existsSync(fixtureManifest) ? JSON.parse(readFileSync(fixtureManifest)).samples : [];
const expectedAttachment = 'Attachment proof: Harbor delivery manifest.\n';
const changedAttachment = 'Attachment proof: Harbor delivery reviewed by owner.\n';
mkdirSync(output, {recursive:true});

function run(command, args) {
  return execFileSync(command, args, {stdio:['ignore','pipe','pipe'], maxBuffer:12*1024*1024, timeout:30000});
}

function independent(path, person, clearCopy) {
  const args = [helper, certificateDir, 'inspect', path, person];
  if (clearCopy) args.push('--clear-copy', clearCopy);
  return JSON.parse(run(python,args));
}

function source(id, bytes, person, pass = password) {
  return {id, name:id + '.pdf', bytes, history:[], cursor:0, cleanCursor:0,
    ...(person ? {pdfRecipient:{bundle:readFileSync(join(certificateDir, person + '.p12')), password:pass}} : {})};
}

function filterName(model, value) {
  return model.resolve(value)?.value;
}

function filterParameters(model, stream) {
  const raw = model.resolve(stream.dict.entries.DecodeParms);
  return model.resolve(Array.isArray(raw) ? raw[0] : raw)?.entries;
}

function structure(bytes, legacy) {
  const model = parsePdfDocumentModel(bytes);
  const config = model.resolve(model.trailer.entries.Encrypt).entries;
  const clevel = legacy ? 4 : 5;
  const bits = legacy ? 128 : 256;
  const method = legacy ? 'AESV2' : 'AESV3';
  assert.equal(model.header.version, legacy ? '1.7' : '2.0');
  assert.deepEqual([filterName(model,config.Filter), filterName(model,config.SubFilter), config.V], ['Adobe.PubSec','adbe.pkcs7.s5',clevel]);
  assert.equal(config.Length, legacy ? 128 : undefined);
  assert.equal(config.P, legacy ? 0 : undefined);
  const filter = 'DefaultCryptFilter';
  assert.deepEqual([config.StmF,config.StrF,config.EFF].map(value=>filterName(model,value)), [filter,filter,filter]);
  const cf = model.resolve(model.resolve(config.CF).entries[filter]).entries;
  assert.deepEqual([filterName(model,cf.Type),filterName(model,cf.CFM),cf.Length,filterName(model,cf.AuthEvent),cf.EncryptMetadata],
    ['CryptFilter',method,bits,'DocOpen',false]);
  assert.equal(model.security.cryptFilters[0].lengthBytes, bits / 8);
  assert.equal(cf.Recipients.length, 2);
  assert.deepEqual(model.security.publicKeyHandler.recipientEnvelopes.map(entry=>[entry.format,entry.recipientCount]),
    [['CMS EnvelopedData',1],['CMS EnvelopedData',1]]);
  const pageContents = model.resolve(model.getPages()[0].dict.entries.Contents);
  const drawStream = model.resolve(pageContents[0]);
  const publicStream = model.resolve(pageContents[1]);
  const metaStream = model.resolve(model.catalog.entries.Metadata);
  const parameters = [publicStream,metaStream].map(stream=>filterParameters(model,stream));
  assert.deepEqual(parameters.map(params=>[filterName(model,params?.Type),filterName(model,params?.Name)]),
    [['CryptFilterDecodeParms','Identity'],['CryptFilterDecodeParms','Identity']]);
  assert.ok(metaStream.data.includes(Buffer.from('Harbor public metadata')));
  assert.ok(!drawStream.data.includes(Buffer.from('Harbor manifest')));
  assert.ok(!bytes.includes(Buffer.from(expectedAttachment)));
  return {model,config,bits,method};
}

async function render(id, clearPath) {
  const records = [];
  for (const page of [1,2]) {
    const native = Buffer.from((await driver.render(id,page,new AbortController().signal)).bytes);
    const independentRaster = run('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',clearPath]);
    assert.ok(native.length > 2800 && independentRaster.length > 2800);
    writeFileSync(join(output,`${id}-echo-page-${page}.png`), native);
    writeFileSync(join(output,`${id}-poppler-page-${page}.png`), independentRaster);
    records.push({echo:digest(native),poppler:digest(independentRaster)});
  }
  return records;
}

async function checkFixture(name) {
  const legacy = name.startsWith('pdf17');
  const littleEndian = name.endsWith('-le.pdf');
  const id = littleEndian ? 'pdf17-le' : legacy ? 'pdf17' : 'pdf20';
  const path = join(fixtures,name);
  const original = readFileSync(path);
  if (frozenFixtures.length) assert.equal(digest(original),frozenFixtures.find(record=>record.file===name)?.sha256);
  const {model,config,bits,method} = structure(original,legacy);
  const originalClear = join(output,`${id}-independent-original-clear.pdf`);
  const independentOwner = independent(path,'alina',originalClear);
  assert.deepEqual([independentOwner.authenticated,independentOwner.owner,independentOwner.edit,independentOwner.copy,independentOwner.print],
    [true,true,true,true,true]);
  const independentGuest = independent(path,'bruno');
  assert.equal(independentGuest.authenticated,true);
  assert.deepEqual(independentGuest.ownerBits,{big:littleEndian,little:!littleEndian});
  if (!littleEndian) assert.deepEqual([independentGuest.owner,independentGuest.edit,independentGuest.copy,independentGuest.print],
    [false,false,false,false]);
  assert.deepEqual(independent(path,'unrelated'),{authenticated:false});
  assert.equal(independentOwner.attachment,expectedAttachment);
  assert.match(independentOwner.metadata,/Harbor public metadata/u);
  await assert.rejects(driver.open(source(id+'-locked',original)),{code:'pdf-certificate-required'});
  await assert.rejects(driver.open(source(id+'-wrong',original,'unrelated')),{code:'pdf-certificate-required'});
  await assert.rejects(driver.open(source(id+'-password',original,'alina','wrong-test-password')),{code:'pdf-certificate-required'});

  const guest = id + '-guest';
  await driver.open(source(guest,original,'bruno'));
  const guestSecurity = await driver.project(guest,{view:'security'});
  assert.equal(guestSecurity.certificateEncrypted,true);
  assert.deepEqual([guestSecurity.writable,guestSecurity.access.authenticatedAs,guestSecurity.access.copy,guestSecurity.access.print,guestSecurity.access.modify],
    [undefined,'user',false,false,false]);
  assert.throws(()=>driver.editable(guest),/仅可预览/u);
  const guestPreview = await driver.project(guest,{page:1});
  assert.deepEqual(guestPreview.pages[0].textItems,[]);
  assert.equal(guestPreview.attachments.length,1);
  await assert.rejects(driver.asset(guest,guestPreview.attachments[0].resourceId),/不允许导出/u);
  await assert.rejects(driver.project(guest,{view:'text'}),/不允许复制/u);
  await assert.rejects(driver.project(guest,{page:1,print:true}),/不允许打印/u);
  assert.ok((await driver.render(guest,1,new AbortController().signal)).bytes.length > 2800);
  driver.close(guest);
  if (littleEndian) {
    const forgedVersion = Buffer.from(original);
    Buffer.from('%PDF-2.0').copy(forgedVersion, 0);
    const raisedVersion = id + '-raised-version';
    await driver.open(source(raisedVersion,forgedVersion,'bruno'));
    assert.deepEqual(await driver.project(raisedVersion,{view:'security'}),guestSecurity);
    assert.throws(()=>driver.editable(raisedVersion),/仅可预览/u);
    driver.close(raisedVersion);
  }

  const owner = id + '-original';
  await driver.open(source(owner,original,'alina'));
  const ownerSecurity = await driver.project(owner,{view:'security'});
  assert.deepEqual([ownerSecurity.writable,ownerSecurity.access.authenticatedAs,ownerSecurity.access.method,
    ownerSecurity.access.keyLengthBits,ownerSecurity.access.encryptMetadata,ownerSecurity.access.print,ownerSecurity.access.copy],
  [true,'owner',method,bits,false,true,true]);
  assert.deepEqual(Buffer.from(await driver.serialize(owner,true)),original);
  const renderedOriginal = await render(owner,originalClear);
  const initial = await driver.project(owner,{page:1});
  const existing = initial.pages[0].textItems.find(item=>item.text === 'Independent certificate sample');
  const clear = initial.pages[0].textItems.find(item=>item.text === 'Public layout rail');
  assert.ok(existing?.editTarget && clear?.editTarget);
  assert.equal(Buffer.from((await driver.asset(owner,initial.attachments[0].resourceId)).bytes).toString(),expectedAttachment);
  driver.apply(owner,{kind:'pdf.replaceText',pageNumber:1,target:existing.editTarget,text:replaced});
  const updatedPage = await driver.project(owner,{page:1});
  const clearBefore = updatedPage.pages[0].textItems.find(item=>item.text === 'Public layout rail');
  assert.ok(clearBefore?.editTarget);
  driver.apply(owner,{kind:'pdf.replaceText',pageNumber:1,target:clearBefore.editTarget,text:publicLabel});
  driver.apply(owner,{kind:'pdf.appendText',pageNumber:1,fontSize:12,x:33,y:64,text:appended});
  driver.apply(owner,{kind:'pdf.updateAttachment',attachmentId:initial.attachments[0].id,
    description:'Harbor manifest reviewed',dataBase64:Buffer.from(changedAttachment).toString('base64')});
  const edited = Buffer.from(await driver.serialize(owner,false));
  const editedPath = join(output,name.replace(/\.pdf$/u,'-native-reopened.pdf'));
  writeFileSync(editedPath,edited);
  assert.deepEqual(edited.subarray(0,original.length),original);
  assert.ok(!edited.includes(Buffer.from(appended)));
  assert.ok(edited.includes(Buffer.from(publicLabel)));
  assert.ok(!edited.includes(Buffer.from(changedAttachment)));
  assert.deepEqual(readFileSync(path),original);
  const reopened = structure(edited,legacy);
  assert.deepEqual(reopened.config,config);
  assert.equal(reopened.model.xref.revisions.length,model.xref.revisions.length+1);
  assert.equal(reopened.model.security.fileIds[0],model.security.fileIds[0]);
  assert.notEqual(reopened.model.security.fileIds[1],model.security.fileIds[1]);
  const editedClear = join(output,`${id}-independent-native-reopened-clear.pdf`);
  const independentEdited = independent(editedPath,'alina',editedClear);
  assert.equal(independentEdited.version,independentOwner.version);
  assert.equal(independentEdited.attachment,changedAttachment);
  assert.equal(independentEdited.metadata,independentOwner.metadata);
  assert.ok(independentEdited.pages[0].includes(appended));
  assert.ok(independentEdited.pages[0].includes(replaced));
  assert.ok(independentEdited.pages[0].includes(publicLabel));
  assert.ok(!independentEdited.pages[0].includes('Independent certificate sample'));
  assert.equal(independentEdited.pages[1],independentOwner.pages[1]);
  const independentEditedGuest = independent(editedPath,'bruno');
  assert.deepEqual(independentEditedGuest,{...independentGuest,pages:independentEdited.pages,attachment:changedAttachment});
  assert.deepEqual(independent(editedPath,'unrelated'),{authenticated:false});

  const ownerReopened = id + '-reopened';
  await driver.open(source(ownerReopened,readFileSync(editedPath),'alina'));
  assert.deepEqual(await driver.project(ownerReopened,{view:'security'}),ownerSecurity);
  const renderedEdited = await render(ownerReopened,editedClear);
  assert.notEqual(renderedEdited[0].echo,renderedOriginal[0].echo);
  assert.notEqual(renderedEdited[0].poppler,renderedOriginal[0].poppler);
  assert.deepEqual(renderedEdited[1],renderedOriginal[1]);
  const preview = await driver.project(ownerReopened,{page:1});
  assert.ok(preview.pages[0].textItems.some(item=>item.text === appended));
  assert.equal(Buffer.from((await driver.asset(ownerReopened,preview.attachments[0].resourceId)).bytes).toString(),changedAttachment);
  driver.close(owner);
  driver.close(ownerReopened);
  return {name,version:independentOwner.version,method,ownerPermissions:ownerSecurity.access,
    guestPermissions:guestSecurity.access,originalSha256:digest(original),editedSha256:digest(edited),
    renderedOriginal,renderedEdited,editedPath};
}

try {
  const records = [];
  for (const name of sourceNames) records.push(await checkFixture(name));
  const exposed = join(output,'pdf20-independent-original-clear.pdf');
  const nativeCopy = await protectPdfCertificates(readFileSync(exposed),{
    method:'certificate',certificates:['alina','bruno'].map(person=>readFileSync(join(certificateDir,person+'.crt'))),
    permissions:['print','copy'],encryptMetadata:false,
  });
  const protectedPath = join(output,'pdf20-native-certificate-protection.pdf');
  writeFileSync(protectedPath,nativeCopy);
  const model = parsePdfDocumentModel(nativeCopy);
  const config = model.resolve(model.trailer.entries.Encrypt).entries;
  assert.equal(config.P,undefined);
  assert.equal(config.Length,undefined);
  assert.equal(config.CF.entries.DefaultCryptFilter.entries.Length,256);
  const publicWriterProof = independent(protectedPath,'bruno');
  assert.deepEqual([publicWriterProof.authenticated,publicWriterProof.owner,publicWriterProof.edit,publicWriterProof.copy,publicWriterProof.print],
    [true,false,false,true,true]);
  assert.deepEqual(independent(protectedPath,'alina'),publicWriterProof);
  assert.deepEqual(independent(protectedPath,'unrelated'),{authenticated:false});
  const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  const results=records.map(record=>({source:join(fixtures,record.name),sourceSha256:record.originalSha256,
    reopened:record.editedPath,reopenedSha256:record.editedSha256,version:record.version,pages:record.renderedEdited.length,status:'verified'}));
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,verified:results.length,unverified:0},results,records,publicWriterProof:{
    path:protectedPath,sha256:digest(nativeCopy),certRecipientPermissions:publicWriterProof,
  }},null,2)+'\n');
  console.log('Verified PDF 1.7 AES-128 and PDF 2.0 AES-256 certificate rendering and native edit/reopen.');
} finally { await driver.release(); }
