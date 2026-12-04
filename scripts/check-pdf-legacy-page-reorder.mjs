import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const root=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-legacy-page-reorder');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const packageDir=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=path=>import(pathToFileURL(join(packageDir,path)).href);
const {create:pdfFormat}=await load('format.js');
const {loadProtectedPdfForReading:readPdf}=await load('engine/pdfRuntime/document/pdfDocumentAccess.js');
const {createPdf2DocumentSession}=await load('engine/pdfRuntime/editing/pdfDocumentSession.js');
const {openPdfLegacyPageReorder}=await load('engine/pdfRuntime/editing/pdfLegacyPageReorder.js');
const {createPdfIncrementalUpdate,parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');

const folder=join(root,'arlington-legacy-rc4-page-order');
const owner='fixture-reorder-owner';
const reader='fixture-reorder-reader';
const move={kind:'pdf.movePage',pageNumber:1,position:2};
const textEdit={kind:'pdf.setMetadata',values:{Title:'Protected draft title'}};
const format=pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const documentSource=(id,bytes,password)=>({id,name:id,bytes,password,history:[],cursor:0,cleanCursor:0});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const signal=new AbortController().signal;
const pageText=content=>content.pages[0].textItems.map(item=>item.text).join(' ');
const reopen=(bytes,password)=>readPdf(bytes,password);
const echo=async(id,page)=>sha((await format.render(id,page,signal)).bytes);
const poppler=(file,page)=>sha(execFileSync(process.env.MOKREW_PDF_POPPLER??'pdftoppm',
  ['-upw',reader,'-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',file],{stdio:['ignore','pipe','pipe']}));
mkdirSync(output,{recursive:true});
const report=[];
const roundtrips=[];

for (const family of ['standard','compatibility']) {
  for (const bits of [56,96,128]) {
    const filename=family+'-rc4-'+bits+'.pdf';
    const path=join(folder,filename);
    const source=readFileSync(path);
    const id='owner-'+filename;
    const readerId='reader-'+filename;
    const savedId='saved-'+filename;
    const savedPath=join(output,'reordered-'+filename);
    const locked=parsePdfDocumentModel(source);
    const before=reopen(source,owner);
    const initialKey=before.catalog.entries.Pages;
    const initialValue=before.resolve(initialKey);
    const permitted=openPdfLegacyPageReorder(locked,before);
    assert.ok(permitted);
    const newRoot=value=>({kind:'dict',entries:{...initialValue.entries,Kids:[...initialValue.entries.Kids].reverse(),...value}});
    const invalidValues=['exposed',{kind:'hex-bytes',data:Buffer.from('exposed')},
      {kind:'stream',dict:{kind:'dict',entries:{}},data:Buffer.alloc(1)}];
    for (const value of invalidValues) {
      assert.throws(()=>permitted.protectObject(before,initialKey,newRoot({Probe:[value]})),/structural page-tree/u);
    }
    assert.throws(()=>permitted.protectObject(before,initialKey,newRoot({Count:1})),/original page references/u);
    assert.throws(()=>permitted.protectObject(before,before.getPages()[0].pageRef,newRoot({})),/structural page-tree/u);
    assert.throws(()=>createPdfIncrementalUpdate(before,{objects:[],trailerEntries:{Encrypt:null}},permitted),/Cannot change|cannot change/u);
    permitted.close();
    assert.equal(permitted.matches(before),false);
    await assert.rejects(format.open(documentSource(readerId,source,'incorrect')),{code:'pdf-password-required'});
    await format.open(documentSource(readerId,source,reader));
    assert.throws(()=>format.editable(readerId),/仅可预览/u);
    const readerAccess=await format.project(readerId,{view:'security'});
    assert.equal(readerAccess.access.copy,false);
    assert.equal(readerAccess.access.authenticatedAs,'user');
    assert.ok(!readerAccess.legacyPageReorderOnly);
    await format.open(documentSource(id,source,owner));
    const projected=await format.project(id,{page:1});
    assert.equal(projected.pdfLegacyPageReorderOnly,true);
    assert.ok(!projected.pdfWritableProtected);
    assert.match(pageText(projected),/Owner authorization exhibit/u);
    const echoBefore=await Promise.all([echo(id,1),echo(id,2)]);
    assert.notEqual(...echoBefore);
    assert.throws(()=>format.apply(id,textEdit),/只允许移动页面/u);
    assert.throws(()=>format.apply(id,{kind:'pdf.keepPages',pageNumbers:[2]}),/只允许移动页面/u);
    format.apply(id,move);
    assert.match(pageText(await format.project(id,{page:1})),/Second page exhibit/u);
    assert.equal(format.undo(id),true);
    assert.deepEqual(Buffer.from(await format.serialize(id,true)),source);
    assert.equal(format.redo(id),true);
    const saved=Buffer.from(await format.serialize(id,false));
    assert.deepEqual(saved.subarray(0,source.length),source);
    assert.match(saved.subarray(source.length).toString('latin1'),
      /^\s*\d+ 0 obj\n<< \/Type \/Pages \/Count 2 \/Kids \[\d+ 0 R \d+ 0 R\] >>\nendobj\nxref\n/u);
    writeFileSync(savedPath,saved);
    for (const password of [owner,reader]) {
      const reopened=reopen(saved,password);
      assert.equal(reopened.header.version,'1.4');
      assert.equal(reopened.security.decryption.authenticatedAs,password===owner?'owner':'user');
      assert.equal(reopened.security.decryption.keyLengthBits,bits);
      assert.equal(reopened.security.version,2);
      assert.equal(reopened.security.revision,3);
      assert.deepEqual(reopened.resolve(reopened.trailer.entries.Encrypt),locked.resolve(locked.trailer.entries.Encrypt));
      assert.equal(reopened.security.permissions,before.security.permissions);
      assert.equal(reopened.security.fileIds[0],before.security.fileIds[0]);
      assert.notEqual(reopened.security.fileIds[1],before.security.fileIds[1]);
      assert.equal(reopened.xref.revisions.length,before.xref.revisions.length+1);
      assert.deepEqual(reopened.getPages().map(page=>page.pageRef),before.getPages().map(page=>page.pageRef).reverse());
    }
    await format.open(documentSource(savedId,saved,owner));
    assert.deepEqual(await Promise.all([echo(savedId,1),echo(savedId,2)]),echoBefore.toReversed());
    const independentBefore=[poppler(path,1),poppler(path,2)];
    assert.notEqual(...independentBefore);
    assert.deepEqual([poppler(savedPath,1),poppler(savedPath,2)],independentBefore.toReversed());
    format.apply(savedId,{kind:'pdf.keepPages',pageNumbers:[2,1]});
    assert.match(pageText(await format.project(savedId,{page:1})),/Owner authorization exhibit/u);
    assert.deepEqual(readFileSync(path),source);
    report.push({file:filename,ownerAndReader:true,bits,pageOrderChanged:true,sourceAndCiphertextPreserved:true,
      rejectedOtherEdits:true,echoSourcePixels:echoBefore,popplerSourcePixels:independentBefore});
    roundtrips.push({status:'verified',source:path,sourceSha256:sha(source),reopened:savedPath,reopenedSha256:sha(saved),
      version:'1.4',pages:2,renderers:['mokrew','Poppler'],edit:'native page-tree reorder',bits});
  }
}
for (const exclusion of ['labels','signature-dictionary']) {
  const path=join(folder,'standard-rc4-96-'+exclusion+'.pdf');
  const source=readFileSync(path);
  const role=reopen(source,owner).security.decryption.authenticatedAs;
  assert.equal(role,'owner');
  assert.throws(()=>createPdf2DocumentSession(path,source,{password:owner}),exclusion==='labels'
    ? /explicit writable security context/u : {code:'PDF_SIGNED_EDITING_BLOCKED'});
  await format.open(documentSource(exclusion,source,owner));
  assert.throws(()=>format.editable(exclusion),/仅可预览/u);
  assert.ok(!(await format.project(exclusion,{view:'security'})).legacyPageReorderOnly);
}
writeFileSync(join(output,'report.json'),JSON.stringify({files:report,restrictedSamples:['labels','signature-dictionary']},null,2)+'\n');
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:sha(readFileSync(join(tree,'tree-lock.json'))),
  files:roundtrips.length,verified:roundtrips.length},results:roundtrips},null,2)+'\n');
console.log('Legacy RC4 page order: six native saves and two restriction checks passed.');
