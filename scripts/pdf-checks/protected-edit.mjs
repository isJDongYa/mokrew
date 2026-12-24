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
import {createAgentWorkspace, readToolResult} from '../document-agent-fixture.mjs';
import {test, describe} from 'node:test';
import {installed, buildId} from '../document-check.mjs';
import {fixtures as root, out, engine, sha} from './support/runtime.mjs';
import {pdfDriver, protectedSource} from './support/format-driver.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';

import {existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync} from 'node:fs';
import {basename, join} from 'node:path';

import {DatabaseSync} from 'node:sqlite';

import {qpdf, user, owner, buildProtectedFiles} from './support/protected-files.mjs';

const registered = join(root,'arlington-authored-protected-edit');
const {parsePdfDocumentModel} = await engine('document/pdfDocumentModel');
const {loadProtectedPdfForReading,summarizePdfAccess} = await engine('document/pdfDocumentAccess');
const {createPdf2DocumentSession} = await engine('editing/pdfDocumentSession');
const {objectKey} = await installed('document/dist/pdf/syntax/pdfValues.js');
const secretText = 'PROTECTED AST CHECK 92';
const title = '受保护原生保存 · calibration';
const proof = [];

const signal = new AbortController().signal;

const pageText = page=>page.textItems.map(item=>item.text).join(' ');

async function raster(driver,id,page) {
  const image = await driver.render(id,page,signal);
  assert.equal(image.mimeType,'image/png');
  assert.ok(image.bytes.length>500);
  return sha(image.bytes);
}

function referenceRaster(file,page,password) {
  const bytes = execFileSync('pdftoppm',[...(password ? ['-opw',password] : []),'-r','72','-f',String(page),'-l',String(page),
    '-singlefile','-png',file],{stdio:['ignore','pipe','pipe'],maxBuffer:12*1024*1024});
  assert.ok(bytes.length>500);
  return sha(bytes);
}

function checkProtection(original,reopened,readerPassword=user,ownerPassword=owner) {
  const before = loadProtectedPdfForReading(original,ownerPassword);
  const after = loadProtectedPdfForReading(reopened,ownerPassword);
  assert.deepEqual(after.trailer.entries.Encrypt,before.trailer.entries.Encrypt);
  assert.deepEqual(after.resolve(after.trailer.entries.Encrypt),before.resolve(before.trailer.entries.Encrypt));
  assert.equal(after.security.fileIds[0],before.security.fileIds[0]);
  assert.notEqual(after.security.fileIds[1],before.security.fileIds[1]);
  assert.equal(after.xref.revisions.length,before.xref.revisions.length+1);
  assert.deepEqual(summarizePdfAccess(after),summarizePdfAccess(before));
  assert.throws(()=>loadProtectedPdfForReading(reopened,'incorrect-password'),{code:'pdf-password-required'});
  if (readerPassword) {
    const reader = loadProtectedPdfForReading(reopened,readerPassword);
    assert.equal(summarizePdfAccess(reader).authenticatedAs,'user');
    assert.equal(summarizePdfAccess(reader).modify,false);
  }
  return {before,after};
}

const generated=join(out,'inputs');
buildProtectedFiles(generated);
const manifest=folder=>JSON.parse(readFileSync(join(folder,'manifest.json'),'utf8'));
const files=folder=>manifest(folder).records.map(record=>record.filename).sort();
assert.deepEqual(files(generated),files(registered));
assert.equal(manifest(generated).sourceSha256,manifest(registered).sourceSha256);

for(const [variant,folder] of [['registered',registered],['generated',generated]]){
  describe(variant,()=>{
    const output=join(out,variant);
    mkdirSync(output,{recursive:true});
    const profile=manifest(folder);
    const fileFromRecord=filename=>join(folder,filename);

    test('owner-only PDF 2.0 AESV3 history retains encryption, passwords, policy and render across native AST save',async()=>{
      for (const record of profile.records.filter(row=>row.filename.includes('aes-r6'))) {
        const source = fileFromRecord(record.filename);
        const bytes = readFileSync(source);
        assert.equal(sha(bytes),record.sha256);
        const {filename} = record;
        const format = pdfDriver();
        const userId = 'reader-'+filename;
        const ownerId = 'owner-'+filename;
        const reopenedId = 'reopened-'+filename;
        try {
          await assert.rejects(format.open(protectedSource(ownerId,bytes)),{code:'pdf-password-required'});
          await assert.rejects(format.open(protectedSource(ownerId,bytes,'incorrect')),{code:'pdf-password-required'});
          await format.open(protectedSource(userId,bytes,user));
          assert.throws(()=>format.editable(userId),/仅可预览/u);
          assert.equal((await format.project(userId,{view:'security'})).access.copy,false);
          await assert.rejects(format.project(userId,{view:'text'}),/不允许复制/u);
          for (const scope of ['overview','text','search','fields','objects','object','content-stream','node',
            'paragraphs','tables','annotations','outline','selection','attachments','diagnostics','compilation']) {
            await assert.rejects(format.project(userId,{view:'pdf-agent-ast',selector:{scope,page:1,
              objectNumber:1,nodeId:'pdf:object:1:0',query:'a'}}),/不允许读取文档内容/u);
          }
          for (const view of ['page-image','ocr','compare-pdf-page','scan-export','form-data','annotation-data']) {
            await assert.rejects(format.project(userId,{view,page:1}),/不允许复制/u);
          }
          assert.throws(()=>format.apply(userId,{kind:'document.batch',commands:[
            {kind:'pdf.insertBlankPage',position:1},{kind:'pdf.appendText',text:'denied',pageNumber:1,x:10,y:10}
          ]}),/仅可预览/u);
          await format.open(protectedSource(ownerId,bytes,owner));
          format.editable(ownerId);
          assert.equal((await format.project(ownerId,{view:'security'})).writable,true);
          const summary=await format.project(ownerId,{view:'pdf-agent-ast',selector:{scope:'overview'}});
          assert.equal(summary.documentId,ownerId);
          assert.equal(summary.permissions.copy,true);
          assert.equal(summary.capabilities.edit,true);
          const rewrite=await format.project(ownerId,{view:'pdf-agent-ast',selector:{scope:'compilation',mode:'full'}});
          assert.ok(!rewrite.canCompile && rewrite.blockers.some(reason=>reason.code==='encryption'));
          const tree=await format.project(ownerId,{view:'pdf-agent-ast',selector:{scope:'text',page:1}});
          assert.equal(tree.documentId,ownerId);
          assert.ok(tree.items.length);
          assert.equal((await format.project(ownerId,{page:1})).pdfWritableProtected,true);
          assert.deepEqual(await format.serialize(ownerId,true),bytes);
          await assert.rejects(format.project(ownerId,{view:'page-copy',pageNumbers:[1]}),/unencrypted/u);
          const pages = (await format.project(ownerId,{pageLimit:0})).pageCount;
          assert.ok(pages>0);
          const sourceRaster = [];
          for (let page=1;page<=pages;page++) sourceRaster.push({
            page,echo:await raster(format,ownerId,page),poppler:referenceRaster(source,page,owner),
          });
          format.apply(ownerId,{kind:'pdf.setMetadata',values:{Title:title}});
          assert.equal(format.undo(ownerId),true);
          assert.equal(format.redo(ownerId),true);
          const saved = Buffer.from(await format.serialize(ownerId,false));
          assert.deepEqual(saved.subarray(0,bytes.length),bytes);
          assert.equal(saved.subarray(bytes.length).includes(Buffer.from('calibration','latin1')),false);
          const {before,after} = checkProtection(bytes,saved);
          const excluded = before.trailer.entries.Info;
          const changed = excluded ? objectKey(excluded.objectNumber,excluded.generationNumber) : undefined;
          for (const [key,entry] of before.objects) {
            if (key!==changed) assert.deepEqual(after.objects.get(key)?.value,entry.value,key);
          }
          const destination = join(output,basename(source,'.pdf')+'-native-reopened.pdf');
          writeFileSync(destination,saved);
          execFileSync(qpdf,['--password='+user,'--check',destination],{stdio:'pipe'});
          await format.open(protectedSource(reopenedId,saved,owner));
          assert.equal((await format.project(reopenedId,{page:1})).documentInfo.Title,title);
          for (const {page,echo,poppler} of sourceRaster) {
            assert.equal(await raster(format,reopenedId,page),echo);
            assert.equal(referenceRaster(destination,page,owner),poppler);
          }
          if (record.filename.includes('requirement')) {
            const initial = await format.project(reopenedId,{page:1});
            assert.deepEqual(initial.catalogResources.requirements.map(entry=>[entry.type,entry.penalty]),[['Encryption',30]]);
            format.apply(reopenedId,{kind:'pdf.setRequirementPenalty',index:0,penalty:38});
            assert.equal((await format.project(reopenedId,{page:1})).catalogResources.requirements[0].penalty,38);
            const {after:changed} = checkProtection(saved, Buffer.from(await format.serialize(reopenedId,false)));
            const requirement=changed.resolve(changed.resolve(changed.catalog.entries.Requirements)[0]);
            assert.equal(requirement.entries.Penalty,38);
            assert.deepEqual(requirement.entries.Encrypt,changed.trailer.entries.Encrypt);
          }
          proof.push({source,sourceSha256:sha(bytes),reopened:destination,reopenedSha256:sha(saved),pages,
            sourceRender:sourceRaster,status:'verified'});
        } finally { await format.release() }
        assert.deepEqual(readFileSync(source),bytes);
      }
    });

    test('ordinary text, metadata and explicit stream edits preserve the original crypt policy',async()=>{
      const source = fileFromRecord('pdf20-aes-r6-clear-metadata.pdf');
      const bytes = readFileSync(source);
      const format = pdfDriver();
      const id = 'changed-content.pdf';
      try {
        await format.open(protectedSource(id,bytes,owner));
        const before = await raster(format,id,1);
        format.apply(id,{kind:'pdf.appendText',text:secretText,pageNumber:1,x:32,y:84});
        format.apply(id,{kind:'pdf.setCatalogMetadata',xmp:{title:'Public XMP label'},language:'en-GB'});
        const saved = Buffer.from(await format.serialize(id,false));
        assert.ok(!saved.subarray(bytes.length).includes(Buffer.from(secretText)));
        const {after} = checkProtection(bytes,saved);
        assert.equal(after.security.encryptMetadata,false);
        const destination = join(output,'clear-metadata-with-edits.pdf');
        writeFileSync(destination,saved);
        execFileSync(qpdf,['--password='+owner,'--check',destination],{stdio:'pipe'});
        const label = await format.project(id,{page:1});
        assert.ok(pageText(label.pages[0]).includes(secretText));
        assert.equal(label.documentMetadata.title,'Public XMP label');
        const outId = 'reopened-content.pdf';
        await format.open(protectedSource(outId,saved,owner));
        const rasterAfter = await raster(format,outId,1);
        assert.notEqual(before,rasterAfter);
        assert.notEqual(referenceRaster(source,1,owner),referenceRaster(destination,1,owner));
        assert.equal(await raster(format,id,1),rasterAfter);

        const explicitPath = join(root,'comparison-34-r6-explicit-crypt-filters.pdf');
        const mixed = readFileSync(explicitPath);
        const key = 'synthetic-owner-34';
        const originalId = 'mixed-original.pdf';
        await format.open(protectedSource(originalId,mixed,key));
        const session = createPdf2DocumentSession(explicitPath,mixed,{password:key});
        try {
          session.apply({kind:'pdf.setMetadata',values:{Title:'Unencrypted strings remain public when the source specifies Identity'}});
          session.apply({kind:'pdf.appendText',text:secretText,pageNumber:2,x:25,y:100});
          const rewritten = session.save();
          const {before:old,after:next} = checkProtection(mixed,rewritten,null,key);
          assert.deepEqual(next.security.cryptFilters,old.security.cryptFilters);
          const stdCF = next.resolve(next.resolve(next.trailer.entries.Encrypt).entries.CF).entries.StdCF;
          assert.equal(next.resolve(stdCF).entries.Type.value,'CryptFilter');
          const path = join(output,'explicit-mixed-edit.pdf');
          writeFileSync(path,rewritten);
          execFileSync(qpdf,['--password='+key,'--check',path],{stdio:'pipe'});
          const reader = 'mixed-reopened.pdf';
          await format.open(protectedSource(reader,rewritten,key));
          assert.ok(pageText((await format.project(reader,{page:2})).pages[0]).includes(secretText));
          const pages = next.getPages().length;
          const sourceRender = [], reopenedRender = [];
          // Poppler cannot decode the explicit Crypt/Flate combination in these files.
          // Have qpdf independently authenticate and decode before comparing the page pixels.
          const sourceClear = join(output,'explicit-mixed-source-render.pdf');
          const reopenedClear = join(output,'explicit-mixed-edit-render.pdf');
          for (const [encrypted,clear] of [[explicitPath,sourceClear],[path,reopenedClear]]) {
            execFileSync(qpdf,['--password='+key,'--decrypt','--decode-level=all','--stream-data=uncompress',encrypted,clear]);
          }
          for (let page=1; page<=pages; page++) {
            sourceRender.push({echo:await raster(format,originalId,page),poppler:referenceRaster(sourceClear,page)});
            reopenedRender.push({echo:await raster(format,reader,page),poppler:referenceRaster(reopenedClear,page)});
          }
          assert.deepEqual(sourceRender[0],reopenedRender[0]);
          assert.notEqual(sourceRender[1].echo,reopenedRender[1].echo);
          assert.notEqual(sourceRender[1].poppler,reopenedRender[1].poppler);
          assert.deepEqual(sourceRender[2],reopenedRender[2]);
          proof.push({source:explicitPath,sourceSha256:sha(mixed),reopened:path,reopenedSha256:sha(rewritten),
            pages,sourceRender,reopenedRender,referenceRenderer:'qpdf decrypted streams, Poppler rendered pages',status:'verified'});
        } finally { session.close() }
      } finally { await format.release() }
    });

    test('unencrypted cover page retains a real attached encrypted payload, descriptor and hidden collection',async()=>{
      const filename = 'pdf20-encrypted-payload-wrapper.pdf';
      const file = fileFromRecord(filename);
      const bytes = readFileSync(file);
      assert.equal(sha(bytes),profile.records.find(row=>row.filename===filename).sha256);
      const expectedPayload = readFileSync(fileFromRecord('pdf20-aes-r6-requirement.pdf'));
      const format = pdfDriver();
      try {
        await format.open(protectedSource(filename,bytes));
        const snapshot = await format.project(filename,{page:1});
        assert.equal(snapshot.catalogResources.collection.view,'H');
        assert.equal(snapshot.catalogResources.collection.initialDocument,'dispatch-payload.pdf');
        const [record] = snapshot.attachments;
        assert.equal(record.association,'EncryptedPayload');
        assert.deepEqual(record.encryptedPayload,{subtype:'Standard',version:'2.0'});
        assert.ok(pageText(snapshot.pages[0]).includes('Calibration dispatch'));
        const {bytes:payloadBytes} = await format.asset(filename,record.resourceId);
        assert.deepEqual(payloadBytes,expectedPayload);
        assert.throws(()=>loadProtectedPdfForReading(payloadBytes),{code:'pdf-password-required'});
        assert.equal(loadProtectedPdfForReading(payloadBytes,owner).security.revision,6);
        const before = await raster(format,filename,1);
        format.apply(filename,{kind:'pdf.setMetadata',values:{Title:title}});
        const saved = Buffer.from(await format.serialize(filename,false));
        const destination = join(output,'pdf20-encrypted-payload-wrapper-native-reopened.pdf');
        writeFileSync(destination,saved);
        execFileSync(qpdf,['--check',destination],{stdio:'pipe'});
        const reopenedId = 'payload-reopened.pdf';
        await format.open(protectedSource(reopenedId,saved));
        const after = await format.project(reopenedId,{page:1});
        const [reopened] = after.attachments;
        assert.notEqual(reopened.resourceId,record.resourceId);
        assert.deepEqual(after.attachments,[{...record,resourceId:reopened.resourceId}]);
        assert.deepEqual(after.catalogResources.collection,snapshot.catalogResources.collection);
        await assert.rejects(format.asset(reopenedId,record.resourceId),/附件引用已过期/u);
        assert.deepEqual((await format.asset(reopenedId,reopened.resourceId)).bytes,payloadBytes);
        assert.equal(await raster(format,reopenedId,1),before);
        const poppler = referenceRaster(file,1);
        assert.equal(referenceRaster(destination,1),poppler);
        proof.push({source:file,sourceSha256:sha(bytes),reopened:destination,reopenedSha256:sha(saved),pages:1,
          sourceRender:[{page:1,echo:before,poppler}],status:'verified'});
      } finally { await format.release() }
    });
  });
}

test('a user password, pre-AESV2 PDF version and RC4 refuse protected writes',()=>{
  for (const [filename,password] of [
    ['comparison-38-aes-gcm-with-pdf-mac.pdf','synthetic-mac-software-proof-38'],
    ['comparison-34-aes128-calibration-packet.pdf','synthetic-owner-34'],
    ['comparison-34-rc4-calibration-packet.pdf','synthetic-owner-34'],
  ]) {
    const bytes = readFileSync(join(root,filename));
    assert.ok(loadProtectedPdfForReading(bytes,password).getPages().length);
    assert.throws(()=>createPdf2DocumentSession(filename,bytes,{password}),/Encrypted PDF editing is unavailable/u);
  }
});

test('protected workspace drafts use the encrypted vault and replay after restart', async()=>{
  const {storagePaths} = await installed('storage/dist/index.js');
  const fixture = createAgentWorkspace(out);
  const work = fixture.project;
  const state = join(work,'..','runtime');
  const storage = storagePaths(state);
  const audit=[];
  const scanState=phase=>{
    const files=readdirSync(state,{recursive:true,withFileTypes:true}).filter(file=>file.isFile());
    for (const file of files) {
      const data=readFileSync(join(file.parentPath,file.name));
      for (const secret of [owner,user,secretText]) {
        for (const bytes of [Buffer.from(secret),Buffer.from(secret,'utf16le'),Buffer.from(secret,'utf16le').swap16()]) {
          assert.ok(!data.includes(bytes),phase+' leaked protected data in '+file.name);
        }
      }
    }
    assert.ok(files.length);
    audit.push({phase,files:files.length,plainTextMatches:0});
  };
  const path = join(work,'protected-edit-restart.pdf');
  mkdirSync(work,{recursive:true});
  writeFileSync(path,readFileSync(join(registered,'pdf20-aes-r6-object-stream.pdf')));
  try {
    let runtime = await fixture.restart();
    const workspace = await runtime.dispatch('workspace.add',{path:work});
    const scope = {workspace:workspace.id};
    const item = await runtime.dispatch('document.open',{...scope,path,password:owner});
    const target = {...scope,id:item.id};
    await runtime.dispatch('document.mode',{...target,edit:true});
    const service=runtime.tree.startById('mokrew.documents');
    const vault=service.credentials;
    const before=await runtime.dispatch('document.status',target);
    const original=readFileSync(path);
    const read=async()=>(await readToolResult(runtime,workspace.id,'document_read',{id:item.id,pdf:{scope:'text'}})).content;
    const initial=await read();
    const command=()=>runtime.dispatch('document.command',{...target,command:{kind:'pdf.appendText',text:secretText,pageNumber:1,x:35,y:86}});
    const listing=()=>readdirSync(join(storage.credentials,'entries')).sort();
    const known=listing();
    service.credentials=Object.create(vault,{put:{value(){throw new Error('Encrypted history vault unavailable')}}});
    try { await assert.rejects(command(),/Encrypted history vault unavailable/); }
    finally { service.credentials=vault; }
    assert.deepEqual(await runtime.dispatch('document.status',target),before);
    assert.deepEqual(await read(),initial);
    assert.deepEqual(listing(),known);
    assert.deepEqual(readFileSync(path),original);
    assert.ok(!pageText((await runtime.dispatch('document.preview',{...target,page:1})).content.pages[0]).includes(secretText));
    await command();
    const liveText=await read();
    assert.ok(liveText.items.some(i=>i.text===secretText));
    assert.equal(liveText.protectedSource,true);
    const render=async()=>{
      const result=await runtime.dispatch('tool.invoke',{workspace:workspace.id,name:'document_render',
        input:{id:item.id,page:1}});
      assert.ok(result.ok,result.text);
      const [resource]=result.resources;
      assert.ok(resource);
      assert.ok(!runtime.store.read().resources.some(asset=>asset.id===resource));
      const bytes=runtime.resources.bytes(resource);
      assert.equal(bytes.toString('ascii',1,4),'PNG');
      const stream=runtime.resources.stream(resource,new AbortController().signal);
      const chunks=[];
      for await(const buffer of stream.body) chunks.push(buffer);
      assert.deepEqual(Buffer.concat(chunks),bytes);
      assert.throws(()=>runtime.resources.get(resource,{workspaceId:'elsewhere',sessionId:'other'}));
      return resource;
    };
    const image=await render();
    const priorResources=runtime.resources;
    const databasePath = join(storage.workspaces,workspace.id,'sessions.sqlite3');
    const database = new DatabaseSync(databasePath,{readOnly:true});
    let stored;
    try {
      const {value} = database.prepare('SELECT value FROM records WHERE collection = ? AND id = ?')
        .get('documents',item.id);
      assert.ok(!value.includes(secretText));
      stored = JSON.parse(value);
    } finally { database.close(); }
    assert.deepEqual(stored.history,[]);
    assert.equal(stored.protectedHistory.length,1);
    const credential = join(storage.credentials,'entries',stored.protectedHistory.credential);
    assert.ok(!readFileSync(credential).includes(Buffer.from(secretText)));
    scanState('active');
    await runtime.close();
    assert.throws(()=>priorResources.bytes(image));
    scanState('closed');
    runtime = await fixture.restart();
    const result = await runtime.dispatch('document.preview',{...target,page:1});
    assert.ok(pageText(result.content.pages[0]).includes(secretText));
    await runtime.dispatch('document.command',{...target,direction:'undo'});
    assert.ok(!pageText((await runtime.dispatch('document.preview',{...target,page:1})).content.pages[0]).includes(secretText));
    await runtime.dispatch('document.command',{...target,direction:'redo'});
    assert.equal((await runtime.dispatch('document.save',target)).dirty,false);
    const saved = readFileSync(path);
    assert.ok(!saved.includes(Buffer.from(secretText)));
    assert.doesNotThrow(()=>loadProtectedPdfForReading(saved,user));
    execFileSync(qpdf,['--password='+user,'--check',path],{stdio:'pipe'});
    const imageAfterRestart=await render();
    await runtime.dispatch('document.discard',target);
    assert.throws(()=>runtime.resources.bytes(imageAfterRestart));
    assert.equal(existsSync(credential),false);
    await assert.rejects(read());
    scanState('discarded');
    writeFileSync(join(out,'protected-state.json'),JSON.stringify(audit));
  } finally { await fixture.close() }
});

test.after(()=>{
  writeFileSync(join(out,'roundtrip.json'),JSON.stringify({
    summary:{treeLock:buildId(),files:proof.length,verified:proof.length,unverified:0},
    results:proof,
  },null,2)+'\n');
});
