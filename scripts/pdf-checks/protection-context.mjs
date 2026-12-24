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
import { testQpdf as qpdf } from '../document-check.mjs';
import { engine, out, parse, sample, save, setup, sha } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { inflateSync } from 'node:zlib';
import { join } from 'node:path';

const {loadProtectedPdfForReading}=await engine('document/pdfDocumentAccess');
const standard='pdf-34-calibration-packet-protection.pdf';
const explicit='comparison-34-r6-explicit-crypt-filters.pdf';
const mixed='comparison-34-r6-mixed-crypt-filters.pdf';
const owner='synthetic-owner-34',user='synthetic-reader-34';
const status=(ctx,id)=>ctx.send('document.status',{id});
const digest=data=>sha(Buffer.from(data));
const secret=/synthetic-(?:owner|reader)-34|incorrect-synthetic|fileKey|privateKey|BEGIN [A-Z ]*PRIVATE KEY|"standardSecurity"|"fileIds"|"recipients"|"password"|"OE"|"UE"|"Perms"/iu;
const noSecrets=data=>assert.doesNotMatch(JSON.stringify(data),secret);

async function facts(ctx,id) {
  const revision=(await status(ctx,id)).revision;
  const request=(number,signal)=>ctx.runtime.dispatch('document.preview',{workspace:ctx.workspace,id,
    revision:number,view:'security',policy:true},signal);
  await assert.rejects(request(revision+1),/当前 PDF 版本/u);
  await assert.rejects(request(revision,AbortSignal.abort()),/abort|取消/iu);
  const {content,document}=await request(revision);
  assert.equal(document.id,id);
  assert.equal(document.revision,revision);
  noSecrets({content,document});
  return content;
}
async function rejected(ctx,path,credential,attempts) {
  await assert.rejects(ctx.send('document.open',{path,password:credential,editor:true}),error=>{
    assert.equal(error.code,'pdf-password-required');
    const detail=JSON.stringify({...error,message:error.message});
    noSecrets(detail);
    assert.doesNotMatch(detail,/Field intake|NB-032|thumbnail|textItems|data:image|renderResources|resourceId|preview|base64/iu);
    attempts.push({code:error.code,noPreview:true});
    return true;
  });
}

test('PDF-S05-001/002 and KV1-012 distinguish owner and reader, including active and discarded credential scopes',()=>setup(async ctx=>{
  const source=sample(standard),path=join(ctx.project,standard),attempts=[];
  writeFileSync(path,source);
  const failed=()=>rejected(ctx,path,'incorrect-synthetic',attempts);
  await failed();
  assert.deepEqual(readFileSync(path),source);
  const first=await ctx.send('document.open',{path,password:owner,editor:true});
  const authorized=await facts(ctx,first.id);
  const full=(await ctx.send('document.preview',{id:first.id,page:1})).content;
  assert.equal(full.pages[0].textItems[0].text,'Field intake');
  const session=await status(ctx,first.id);
  await failed();
  await rejected(ctx,path,user,attempts);
  assert.deepEqual(await status(ctx,first.id),session);
  await ctx.send('document.discard',{id:first.id});
  await failed();
  await assert.rejects(ctx.send('document.preview',{id:first.id,view:'security',policy:true}));
  const restricted=await ctx.send('document.open',{path,password:user,editor:true});
  assert.notEqual(first.id,restricted.id);
  const limited=await facts(ctx,restricted.id),before=await status(ctx,restricted.id);
  const preview=(await ctx.send('document.preview',{id:restricted.id,page:1})).content;
  assert.deepEqual(preview.pages[0].textItems,[]);
  const printed=(await ctx.send('document.preview',{id:restricted.id,page:1,print:true})).content;
  assert.equal(printed.pdfAccess.printHigh,false);
  assert.equal(printed.pages[0].textItems.length,0);
  for(const scope of ['overview','fields','attachments','text','signatures','compilation'])
    await assert.rejects(ctx.query(restricted.id,scope),/权限/u);
  await assert.rejects(ctx.send('document.mode',{id:restricted.id,edit:true}),/仅可预览/u);
  await failed();
  assert.deepEqual(await status(ctx,restricted.id),before);
  const model=loadProtectedPdfForReading(source,owner);
  const encrypt=model.resolve(model.trailer.entries.Encrypt).entries;
  assert.deepEqual([encrypt.P,encrypt.V,encrypt.R],[772,5,6]);
  for(const [report,role] of [[authorized,'owner'],[limited,'user']]) {
    const {access,policy,protection}=report;
    assert.equal(access.authenticatedAs,role);
    assert.equal(policy.file,role);
    assert.equal(policy.source,'authorized-session-required');
    assert.equal(access.keyLengthBits,256);
    assert.deepEqual(access.permissions,['print','form']);
    assert.deepEqual([protection.permissionBits,protection.version,protection.revision],[encrypt.P,encrypt.V,encrypt.R]);
    assert.deepEqual(protection.defaults,{strings:'AESV3',streams:'AESV3',embeddedFiles:'AESV3'});
    assert.equal(policy.actions.sign,'denied');
    assert.equal(protection.restricted.sign,'protected-document');
  }
  assert.equal(authorized.writable,true);
  for(const action of ['print','printHigh','copy','agentRead','extract','editContent','annotate','fill','assemble','reorder'])
    assert.equal(authorized.policy.actions[action],true);
  assert.equal(limited.policy.actions.print,true);
  assert.equal(limited.policy.actions.assistive,true);
  for(const action of ['printHigh','copy','agentRead','extract','editContent','annotate','assemble','reorder']) {
    assert.equal(limited.policy.actions[action],false);
    assert.equal(limited.protection.restricted[action],'file-permission');
  }
  assert.equal(limited.access.form,true);
  assert.equal(limited.policy.actions.fill,false);
  assert.equal(limited.protection.restricted.fill,'owner-required');
  await ctx.send('document.discard',{id:restricted.id});
  await failed();
  assert.deepEqual(readFileSync(path),source);
  save('roles',{source:sha(source),attempts,authorized,limited,staleRejected:true,cancelled:true,
    textItems:{owner:full.pages[0].textItems.length,reader:preview.pages[0].textItems.length,printed:printed.pages[0].textItems.length}});
}));

test('PDF-S05-003 string, stream, embedded file defaults and per-stream overrides are independent',()=>setup(async ctx=>{
  const comparisons=[];
  for(const filename of [standard,mixed,explicit]){
    const raw=sample(filename),path=join(ctx.project,filename);
    writeFileSync(path,raw);
    const {id}=await ctx.send('document.open',{path,password:owner,editor:true});
    const {protection}=await facts(ctx,id);
    const original=parse(raw).model,clear=loadProtectedPdfForReading(raw,owner);
    const title=doc=>doc.resolve(doc.trailer.entries.Info).entries.Title;
    const strings=filename===standard?'AESV3':'Identity';
    assert.deepEqual(protection.defaults,{strings,streams:'AESV3',embeddedFiles:strings});
    assert.equal(title(original)===title(clear),strings==='Identity');
    assert.equal(title(clear),filename===standard?'Intake calibration protection sample':'PDF34 mixed encryption string stays clear');
    const streams=[];
    for(const number of filename===standard?[28,40]:filename===mixed?[4,8]:[4,8,11,13]) {
      const stream=model=>model.objects.get(number+' 0').value;
      const encrypted=stream(original),plain=stream(clear);
      const identity=number===8||number===13;
      assert.equal(encrypted.data.equals(plain.data),identity);
      if (number===11) assert.equal(encrypted.dict.entries.DecodeParms[0].entries.Name.value,'StdCF');
      if (number===13) assert.equal(encrypted.dict.entries.DecodeParms.entries.Name.value,'Identity');
      let verified;
      if(number===8){
        assert.equal(encrypted.dict.entries.Type.value,'EmbeddedFile');
        assert.match(plain.data.toString(),/^record,reading,disposition/u);
        assert.ok(raw.includes(plain.data));
        verified='original embedded bytes';
      }else {
        const expected=execFileSync(qpdf,['--password='+owner,'--show-object='+number,'--filtered-stream-data',path]);
        if (filename===standard) {
          const decoded=execFileSync(qpdf,['--password='+owner,'--show-object='+number,'--raw-stream-data',path]);
          assert.deepEqual(plain.data,decoded);
        } else assert.deepEqual(identity?plain.data:inflateSync(plain.data),expected);
        verified='independent qpdf stream';
      }
      streams.push({number,identity,bytes:plain.data.length,encrypted:sha(encrypted.data),plain:sha(plain.data),verified});
    }
    comparisons.push({filename,source:sha(raw),protection,title:{equal:strings==='Identity',digest:digest(title(clear))},streams});
    await ctx.send('document.discard',{id});
    assert.deepEqual(readFileSync(path),raw);
  }
  save('defaults',{comparisons});
}));

test('PDF-K-S-003 protected owner field edit keeps the encrypted prefix, permissions and explicit reauthentication',()=>setup(async ctx=>{
  const path=join(ctx.project,standard),bytes=sample(standard);
  writeFileSync(path,bytes);
  const {id}=await ctx.send('document.open',{path,password:owner,editor:true});
  const reference=await facts(ctx,id);
  await ctx.send('document.mode',{id,edit:true});
  const station=async doc=>(await ctx.query(doc,'fields')).items.find(item=>item.name==='station');
  const before=await station(id),history=[before.value];
  assert.equal(before.value,'NB-032');
  const value='NS-591';
  await ctx.tool('document_edit',{id,revision:(await status(ctx,id)).revision,edit:{operation:'setFormFieldValue',fieldName:'station',value}});
  history.push((await station(id)).value);
  await ctx.send('document.command',{id,direction:'undo'});
  history.push((await station(id)).value);
  await ctx.send('document.command',{id,direction:'redo'});
  history.push((await station(id)).value);
  assert.deepEqual(history,['NB-032',value,'NB-032',value]);
  assert.deepEqual(readFileSync(path),bytes);
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const saved=readFileSync(path);
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  assert.ok(saved.length>bytes.length);
  const plain=Buffer.from(value);
  assert.ok(!saved.includes(plain));
  assert.ok(!saved.includes(Buffer.from(plain.toString('hex'))));
  assert.ok(!saved.includes(Buffer.from(value,'utf16le').swap16()));
  const attempts=[];
  await rejected(ctx,path,'incorrect-synthetic',attempts);
  await rejected(ctx,path,undefined,attempts);
  const reader=await ctx.send('document.open',{path,password:user,editor:true});
  const restricted=await facts(ctx,reader.id);
  assert.equal(restricted.access.copy,false);
  assert.equal(restricted.protection.permissionBits,reference.protection.permissionBits);
  await assert.rejects(station(reader.id),/权限/u);
  await ctx.send('document.discard',{id:reader.id});
  const final=await ctx.send('document.open',{path,password:owner,editor:true});
  await ctx.send('document.mode',{id:final.id,edit:true});
  const updated=await station(final.id);
  assert.equal(updated.value,value);
  assert.notEqual(updated.handle.documentId,before.handle.documentId);
  assert.deepEqual(await facts(ctx,final.id),reference);
  assert.deepEqual(readFileSync(path),saved);
  execFileSync(qpdf,['--password='+owner,'--check',path],{stdio:'pipe'});
  writeFileSync(join(out,'encrypted-fields.pdf'),saved);
  save('edited',{source:sha(bytes),output:sha(saved),addedBytes:saved.length-bytes.length,
    field:updated.ref,roles:[reference.access.authenticatedAs,restricted.access.authenticatedAs],
    history:history.map(digest),reopened:digest(updated.value),protected:reference.protection,attempts});
}));
