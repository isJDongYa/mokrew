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
import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {existsSync,readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { verifier, out, save, sample, setup, sha } from './support/runtime.mjs';

const name='pdf-34-calibration-packet-protection.pdf';
const user='synthetic-reader-34',owner='synthetic-owner-34';
const fixture=async(ctx,password)=>{
  const path=join(ctx.project,name);
  writeFileSync(path,sample(name));
  const {id}=await ctx.send('document.open',{path,password,editor:true});
  const call=(service,params)=>ctx.send('document.'+service,{id,...params});
  return {path,id,call,view:async(view,args)=>(await call('preview',{view,...args})).content};
};

test('PDF-KD-013 re-protect an authenticated 34 owner draft without changing the source session',()=>setup(async ctx=>{
  const {id,path,call}=await fixture(ctx,owner);
  await call('mode',{edit:true});
  const state=()=>call('status');
  const station=async id=>(await ctx.query(id,'fields')).items.find(n=>n.name==='station').value;
  const before=await station(id);
  const value='UNIT-348';
  await call('pdfEdit',{revision:(await state()).revision,edit:{operation:'setFormFieldValue',fieldName:'station',value}});
  assert.equal(await station(id),value);
  await call('command',{direction:'undo'});assert.equal(await station(id),before);
  await call('command',{direction:'redo'});assert.equal(await station(id),value);
  const active=await state();
  const target=join(ctx.project,'new-policy.pdf');
  const request={method:'password',path:target,currentPassword:owner,userPassword:'test-reader-replaced-34',
    ownerPassword:'test-owner-replaced-34',permissions:['copy','form'],encryptMetadata:true,revision:active.revision};
  const initialFiles=readdirSync(ctx.project);
  for(const changes of [{currentPassword:user},{currentPassword:'incorrect'},{revision:active.revision-1}]){
    await assert.rejects(call('pdfProtect',{...request,...changes}),/password|密码|已变更|权限|owner/i);
    assert.equal(existsSync(target),false);
    assert.deepEqual(readdirSync(ctx.project),initialFiles);
    assert.deepEqual(await state(),active);
  }
  const receipt=await call('pdfProtect',request);
  const bytes=readFileSync(target);
  assert.equal(receipt.size,bytes.length);
  assert.ok(!bytes.includes(Buffer.from(value))&&!bytes.includes(Buffer.from(value,'utf16le').swap16()));
  assert.deepEqual(readFileSync(path),sample(name));
  assert.deepEqual(await state(),active);assert.equal(active.dirty,true);
  assert.equal(await station(id),value);
  await assert.rejects(call('pdfProtect',request),/已存在/);
  assert.deepEqual(readFileSync(target),bytes);
  await assert.rejects(ctx.send('document.open',{path:target,editor:true,password:owner}),/密码|password/iu);
  const reopened=await ctx.send('document.open',{path:target,editor:true,password:request.userPassword});
  assert.equal(await station(reopened.id),value);
  const policy=(await ctx.send('document.preview',{id:reopened.id,view:'security'})).content;
  assert.equal(policy.access.authenticatedAs,'user');
  assert.equal(policy.access.copy,true);assert.equal(policy.access.modify,false);
  const independent=JSON.parse(execFileSync(verifier,['-c',`
import sys,json,pikepdf as p
with p.open(sys.argv[1],password=sys.stdin.read(),attempt_recovery=False) as doc:
 assert doc.is_encrypted and not doc.check_pdf_syntax()
 assert doc.allow.extract and doc.allow.modify_form and not doc.allow.modify_other
 values={str(f.T):str(f.V) for f in doc.Root.AcroForm.Fields if f.get('/V')}
 assert values['station']=='UNIT-348'
 print(json.dumps([doc.encryption.R,values['station']]))
`,target],{encoding:'utf8',input:request.userPassword}));
  writeFileSync(join(out,'KD-013.pdf'),bytes);
  save('KD-013',{name,before,value,source:sha(sample(name)),digest:sha(bytes),active:active.revision,
    ownerDraftUnchanged:true,failedWrites:3,protectedCopy:policy.access.permissions,independent});
}));

test('PDF-K-LOCAL-003 no-copy credential rejects extraction, table analysis, recognition and conversions',()=>setup(async ctx=>{
  const {id,path,view,call}=await fixture(ctx,user);
  const before=await call('status');
  assert.equal((await view('security')).access.copy,false);
  const attempts=[];
  const denied=async(label,run)=>assert.rejects(run(),err=>{
    attempts.push({label,reason:err.message});
    assert.doesNotMatch(err.message,/NB-032|NORTH BAY|synthetic-/);
    return /权限|不允许|未授权|仅可预览|限制|复制|读取|permission|encrypted|受保护|加密|只读|导出/iu.test(err.message);
  });
  for(const scope of ['text','tables','search','objects','attachments','ocr-candidates'])
    await denied(scope,()=>ctx.query(id,scope,{page:1,...(scope==='search'?{query:'NORTH BAY'}:{})}));
  for(const projected of ['text','form-data','page-image','scan-export','pdf-image-export','ocr','ocr-layer-copy',
    'pdf-docx-conversion','pdf-pptx-conversion','pdf-xlsx-conversion'])
    await denied(projected,()=>view(projected,{page:1,pages:[1],languages:[]}));
  await denied('document_render',()=>ctx.tool('document_render',{id,page:1}));
  assert.deepEqual(await call('status'),before);
  assert.deepEqual(readdirSync(ctx.project),[name]);assert.deepEqual(readFileSync(path),sample(name));
  save('K-LOCAL-003',{name,source:sha(sample(name)),attempts});
}));

test('PDF-U13-011 authenticated owner snapshot is saved only to a separate unencrypted file',()=>setup(async ctx=>{
  const {id,path,call}=await fixture(ctx,owner);
  const output=join(ctx.project,'review-copy.pdf');
  const field=async id=>(await ctx.query(id,'fields')).items.find(x=>x.name==='station').value;
  const original=await field(id),edited='INSPECT-34';
  await call('mode',{edit:true});
  await call('pdfEdit',{revision:(await call('status')).revision,edit:{operation:'setFormFieldValue',fieldName:'station',value:edited}});
  assert.equal(await field(id),edited);
  await call('command',{direction:'undo'});assert.equal(await field(id),original);
  await call('command',{direction:'redo'});assert.equal(await field(id),edited);
  const state=await call('status');
  const request={revision:state.revision,path:output,method:'remove-password',currentPassword:owner};
  let blocked=0;
  for(const changes of [{currentPassword:user},{currentPassword:'wrong'},{currentPassword:''},{currentPassword:undefined},
    {revision:state.revision-1},{path},{permissions:[]},{userPassword:''},{recipients:[]}]){
    await assert.rejects(call('pdfProtect',{...request,...changes}));
    assert.equal(existsSync(output),false);
    assert.deepEqual(await call('status'),state);
    assert.deepEqual(readFileSync(path),sample(name));
    blocked++;
  }
  const receipt=await call('pdfProtect',request);
  const bytes=readFileSync(output);
  assert.equal(receipt.size,bytes.length);
  assert.deepEqual(await call('status'),state);
  assert.deepEqual(readFileSync(path),sample(name));
  assert.equal(await field(id),edited);
  await assert.rejects(call('pdfProtect',request),/已存在/);
  const reopened=await ctx.send('document.open',{path:output,editor:true});
  assert.equal(await field(reopened.id),edited);
  const unlocked=(await ctx.send('document.preview',{id:reopened.id,view:'security'})).content;
  assert.equal(unlocked.encrypted,false);
  await assert.rejects(ctx.send('document.pdfProtect',{...request,id:reopened.id,
    revision:(await ctx.send('document.status',{id:reopened.id})).revision,path:join(ctx.project,'not-encrypted.pdf')}),/密码保护/);
  const independent=JSON.parse(execFileSync(verifier,['-c',`
import pikepdf as p,sys,json
with p.open(sys.argv[1],password=sys.stdin.read()) as a,p.open(sys.argv[2],attempt_recovery=False) as b:
 assert a.is_encrypted and not b.is_encrypted and '/Encrypt' not in b.trailer and '/Prev' not in b.trailer
 assert len(a.pages)==len(b.pages)>0
 assert not b.check_pdf_syntax()
 def fields(f):return {str(x.T):str(x.get('/V','')) for x in f.Root.AcroForm.Fields}
 assert fields(a)['station']!=fields(b)['station']=='INSPECT-34'
 assert set(fields(a))==set(fields(b))
 assert a.Root.Metadata.read_bytes()==b.Root.Metadata.read_bytes()
 print(json.dumps(dict(encrypted=False,pages=len(b.pages),field=fields(b)['station'],metadata=True)))
`,path,output],{encoding:'utf8',input:owner}));
  writeFileSync(join(out,'owner-copy.pdf'),bytes);
  save('owner-copy',{source:sha(sample(name)),output:sha(bytes),blocked,original,edited,active:state.revision,independent});
}));

test('PDF-U13-011 user session cannot remove password protection',()=>setup(async ctx=>{
  const {path,call}=await fixture(ctx,user);
  const target=join(ctx.project,'denied.pdf');
  const prior=await call('status');
  for(const credential of [user,owner]){
    await assert.rejects(call('pdfProtect',{revision:prior.revision,path:target,method:'remove-password',currentPassword:credential}),/所有者/);
    assert.equal(existsSync(target),false);
  }
  assert.deepEqual(readFileSync(path),sample(name));
  assert.deepEqual(await call('status'),prior);
}));
