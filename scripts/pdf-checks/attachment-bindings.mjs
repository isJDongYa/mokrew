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
import {invokeInTurn} from '../document-agent-fixture.mjs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {writeFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {installed} from '../document-check.mjs';
import {execFileSync} from 'node:child_process';
import { compile, engine, out, parse, sample, save, setup, sha, verifier } from './support/runtime.mjs';

const {applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
const file='pdf-44-harbor-multiscope-associated-files.pdf',source=sample(file);
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const ast=parse(source),one=ast.model.resolve(ref(8)),two=ast.model.resolve(ref(14));
assert.deepEqual(one.entries.EF,two.entries.EF);
const pair=compile(apply(ast,{objects:[{ref:ref(14),value:{kind:'dict',entries:{
  ...two.entries,F:one.entries.F,UF:one.entries.UF
}}}]}));
const original='item,weight\ncrane,18\n';
const revised='item,weight\ncargo,57\n';
const same='manifest.csv';

test('PDF-KQ-015/KT-008 separate Filespec edits from document-bound attachment reads',()=>setup(async({send,project,query,tool})=>{
  const load=async suffix=>{
    const path=join(project,suffix+'.pdf');
    writeFileSync(path,pair);
    const {id}=await send('document.open',{path,editor:true});
    await send('document.mode',{id,edit:true});
    return {id,path};
  };
  const left=await load('north'),right=await load('south');
  const resource=async(id,resource,revision)=>Buffer.from((await send('document.resource',
    {id,resource,...(revision===undefined?{}:{revision})})).base64,'base64').toString();
  const revision=async id=>(await send('document.status',{id})).revision;
  const checks=[];
  let firstCursor;
  async function check(id,expected) {
    const data=await query(id,'attachments');
    assert.equal(data.origin.id,id);
    assert.equal(data.origin.revision,await revision(id));
    assert.ok(data.snapshot && data.documentId);
    const pages=[];
    let cursor;
    do {
      const part=await query(id,'attachments',{limit:1,...(cursor?{cursor}:{})});
      assert.equal(part.items.length,1);
      assert.equal(part.offset,pages.length);
      assert.equal(part.snapshot,data.snapshot);
      assert.equal(part.documentId,data.documentId);
      assert.equal(part.revision,data.revision);
      pages.push(...part.items);
      cursor=part.nextCursor;
      firstCursor??=cursor;
      assert.ok(pages.length<=data.items.length);
    } while(cursor);
    assert.deepEqual(pages,data.items);
    const items=data.items.filter(item=>item.filename===same);
    assert.equal(items.length,2);
    assert.deepEqual(items.map(item=>item.id),['embedded-file:8:0:UF','embedded-file:14:0:UF']);
    assert.equal(new Set(items.map(item=>item.resourceId)).size,2);
    assert.ok(items.every(item=>item.resourceId.startsWith('pdf-attachment:')));
    assert.doesNotMatch(JSON.stringify(data),/base64|crane,18|cargo,57/iu);
    const status=await revision(id);
    const view=(await send('document.preview',{id,view:'workbench',page:1})).content;
    const preview=view.attachments.filter(item=>item.filename===same);
    assert.deepEqual(preview.map(i=>i.resourceId),items.map(i=>i.resourceId));
    const annotation=(await query(id,'annotations',{page:1})).items.map(a=>a.annotation).find(a=>a.fileAttachment);
    const fromPage=view.pages[0].annotations.find(a=>a.id===annotation.id);
    const fromList=view.annotationIndex.find(a=>a.id===annotation.id);
    assert.equal(fromPage.fileAttachment.resourceId,annotation.fileAttachment.resourceId);
    assert.equal(fromList.fileAttachment.resourceId,annotation.fileAttachment.resourceId);
    assert.ok((await resource(id,annotation.fileAttachment.resourceId,status)).length>0);
    const bytes=[];
    for (const item of items) bytes.push(await resource(id,item.resourceId,status));
    assert.deepEqual(bytes,[original,expected]);
    checks.push({revision:status,document:sha(Buffer.from(id)),tree:sha(Buffer.from(data.documentId)),
      snapshot:sha(Buffer.from(data.snapshot)),pages:pages.length,items:items.map((item,i)=>({
      id:item.id,name:item.filename,hash:sha(Buffer.from(bytes[i])),binding:sha(Buffer.from(item.resourceId))}))});
    return {items,annotation:annotation.fileAttachment.resourceId,status};
  }
  const rejection=[];
  async function denied(kind,id,key,message,version) {
    await assert.rejects(resource(id,key,version),error=>{
      assert.match(error.message,message);
      rejection.push({kind,message:error.message});
      return true;
    });
  }
  const before=await check(left.id,original),remote=await check(right.id,original);
  assert.ok(firstCursor);
  await assert.rejects(query(right.id,'attachments',{limit:1,cursor:firstCursor}),/游标|快照/u);
  assert.notEqual(before.items[1].resourceId,remote.items[1].resourceId);
  await denied('other-document',left.id,remote.items[1].resourceId,/附件引用/u);
  await denied('other-annotation',right.id,before.annotation,/附件引用/u);
  await denied('object-id',right.id,remote.items[1].id,/附件引用/u);
  await tool('document_edit',{id:left.id,revision:before.status,edit:{
    operation:'updateAttachment',attachmentId:before.items[1].id,description:'第二份资源',
    contentType:'text/csv',dataBase64:Buffer.from(revised).toString('base64')}});
  const changed=await check(left.id,revised);
  await assert.rejects(query(left.id,'attachments',{limit:1,cursor:firstCursor}),/游标|快照/u);
  await check(right.id,original);
  await denied('old-tree',left.id,before.items[1].resourceId,/附件引用/u);
  await denied('old-revision',left.id,before.items[1].resourceId,/版本/u,before.status);
  await denied('edited-in-other-document',right.id,changed.items[1].resourceId,/附件引用/u);
  assert.deepEqual(readFileSync(left.path),pair);
  await send('document.command',{id:left.id,direction:'undo'});
  await check(left.id,original);
  await denied('undone-token',left.id,changed.items[1].resourceId,/附件引用/u);
  await denied('old-token-after-undo',left.id,before.items[1].resourceId,/附件引用/u);
  await send('document.command',{id:left.id,direction:'redo'});
  await check(left.id,revised);
  await denied('old-token-after-redo',left.id,changed.items[1].resourceId,/附件引用/u);
  await send('document.save',{id:left.id});
  const saved=readFileSync(left.path);
  assert.deepEqual(saved.subarray(0,pair.length),pair);
  writeFileSync(join(out,'same-name-before.pdf'),pair);
  writeFileSync(join(out,'same-name-after.pdf'),saved);
  await send('document.discard',{id:left.id});
  const reopened=(await send('document.open',{path:left.path,editor:true})).id;
  const after=await check(reopened,revised);
  await denied('closed-document',reopened,changed.items[1].resourceId,/附件引用/u);
  assert.deepEqual(readFileSync(right.path),pair);
  const path=join(project,'read-only.pdf');
  await send('document.pdfProtect',{id:reopened,path,method:'password',permissions:[],
    userPassword:'reader-pair',ownerPassword:'owner-pair',encryptMetadata:true,revision:after.status});
  const protectedId=(await send('document.open',{path,password:'reader-pair',editor:true})).id;
  const panel=(await send('document.preview',{id:protectedId,view:'workbench',page:1})).content;
  assert.equal(panel.pdfAccess.copy,false);
  await assert.rejects(query(protectedId,'attachments'),/权限/u);
  await denied('protected-local',protectedId,panel.attachments[0].resourceId,/权限/u);
  writeFileSync(join(out,'same-name-protected.pdf'),readFileSync(path));
  const oracle=JSON.parse(execFileSync(verifier,['-c',[
    'import json,pikepdf,sys',
    'with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:',
    ' assert not d.check_pdf_syntax()',
    ' files=[d.get_object(i,0) for i in [8,14]]',
    ' assert str(files[0].UF)==str(files[1].UF)=="manifest.csv"',
    ' assert files[0].EF.UF.objgen!=files[1].EF.UF.objgen',
    ' print(json.dumps([f.EF.UF.read_bytes().decode() for f in files]))'
  ].join('\n'),left.path],{encoding:'utf8'}));
  assert.deepEqual(oracle,[original,revised]);
  save('attachments',{source:sha(source),input:sha(pair),saved:sha(saved),protected:sha(readFileSync(path)),checks,rejection,oracle});
}));

test('A rolled-back derived edit restores only bindings from the original AST',async()=>{
  const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
  const {attachmentResources}=await engine('document/pdfAttachmentResources');
  const session=open('binding-rollback.pdf',pair);
  const first=session.ast(),id='embedded-file:8:0:UF';
  const prior=attachmentResources.bind(first,id);
  const result=session.applyDerived({operation:'updateAttachment',attachmentId:id,description:'Rollback'});
  const next=session.ast(),pending=attachmentResources.bind(next,id);
  assert.throws(()=>attachmentResources.resolve(first,prior),/附件引用/u);
  assert.equal(result.rollback(),true);
  assert.equal(session.ast(),first);
  assert.equal(attachmentResources.resolve(first,prior),id);
  assert.throws(()=>attachmentResources.resolve(next,pending),/附件引用/u);
  session.close();
  assert.throws(()=>attachmentResources.resolve(first,prior),/附件引用/u);
});

test('PDF-KT-008 separate conversation references for byte-identical attachments and a protected input',()=>setup(async({runtime,workspace,project,send})=>{
  const owner=runtime.tree.startById('mokrew.documents');
  const file50='pdf-50-canal-native-links-bookmarks-and-text.pdf',file34='pdf-34-calibration-packet-protection.pdf';
  const input=sample(file50),protectedBytes=sample(file34);
  const trace=[],calls=[];
  const {NativeFormat}=await installed('document/dist/native.js');
  const prototype=NativeFormat.prototype,previous={open:prototype.open,project:prototype.project};
  prototype.open=function(doc) {
    if (this.format==='pdf') calls.push({op:'open',id:doc.id,hash:sha(doc.bytes)});
    return previous.open.apply(this,arguments);
  };
  prototype.project=function(id,request) {
    if (this.format==='pdf') calls.push({op:'project',id,view:request.view,scope:request.selector?.scope});
    return previous.project.apply(this,arguments);
  };
  async function chat(name) {
    const {id:session}=await send('session.new',{name});
    const context=owner.context({workspace,session},new AbortController().signal);
    const ctx={...context,callId:'pdf-'+name,turnId:'attachments',session:{...context.session,turns:[]}};
    const attach=bytes=>runtime.resources.create('same-name.pdf',bytes,runtime.tools.scope(ctx),'application/pdf');
    const resource=attach(input);
    const invoke=async(op,args)=>{
      const item={chat:name,op,route:args.resource?'resource':'document',result:'denied'};
      trace.push(item);
      try {
        const reply=await invokeInTurn(runtime,ctx,op,args);
        item.result='allowed';
        return JSON.parse(reply.text);
      } catch (error) {
        item.reason=error.message;
        throw error;
      }
    };
    return {invoke,resource,attach};
  }
  try {
    const a=await chat('left'),b=await chat('right');
    assert.notEqual(a.resource.id,b.resource.id);
    const open=(chat,item)=>chat.invoke('document_open',{resource:item.id});
    const read=(chat,id)=>chat.invoke('document_read',{id,pdf:{scope:'text'}});
    const left=await open(a,a.resource),right=await open(b,b.resource);
    assert.notEqual(left.id,right.id);
    const la=(await read(a,left.id)).content,rb=(await read(b,right.id)).content;
    assert.notEqual(la.snapshot,rb.snapshot);
    assert.equal(la.items[1].text,'UPPER RED TIDE LOWER');
    assert.equal(rb.items[1].text,la.items[1].text);
    const before=calls.length;
    await assert.rejects(open(a,b.resource),/会话|权限/u);
    await assert.rejects(open(b,a.resource),/会话|权限/u);
    await assert.rejects(read(a,right.id),/引用|打开|会话|权限/u);
    await assert.rejects(read(b,left.id),/引用|打开|会话|权限/u);
    const limited=a.attach(protectedBytes);
    await assert.rejects(open(b,limited),/会话|权限/u);
    const afterDenied=calls.length;
    assert.equal(afterDenied,before);
    await assert.rejects(open(a,limited),{code:'pdf-password-required'});
    const path=join(project,'restricted.pdf');
    writeFileSync(path,protectedBytes);
    const {id}=await send('document.open',{path,editor:true,password:'synthetic-reader-34'});
    let blocked;
    await assert.rejects(send('tool.invoke',{name:'document_read',input:{id,pdf:{scope:'attachments'}}}),error=>{
      assert.equal(error.result.ok,false);
      assert.match(error.result.text,/权限/u);
      blocked=error.result.text;
      return true;
    });
    const allowed=calls.filter(i=>i.view==='pdf-agent-ast' && i.scope==='text');
    assert.deepEqual(allowed.map(i=>i.id),[left.id,right.id]);
    await send('document.discard',{id:left.id});
    const reopened=await open(a,a.resource);
    assert.notEqual(reopened.id,left.id);
    const fresh=(await read(a,reopened.id)).content;
    assert.equal(fresh.items[1].text,la.items[1].text);
    await assert.rejects(open(b,a.resource),/会话|权限/u);
    save('sessions',{source:sha(input),restricted:sha(protectedBytes),trace,calls,
      beforeDenied:before,afterDenied,verifiedReader:blocked,reopened:reopened.id});
  } finally { Object.assign(prototype,previous); }
}));
