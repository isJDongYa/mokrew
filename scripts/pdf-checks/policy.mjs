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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test, after } from 'node:test';
import { registerHooks } from 'node:module';
import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'node:fs';
import { join } from 'node:path';
// Intercept only the compiled candidate, before the actual reopen verifier.
const faultKey=Symbol.for('mokrew.verify.output-fault');
const hooks=registerHooks({load(url,context,next){
  const result=next(url,context);
  if(url.endsWith('/document/dist/native.js') && result.format==='module') {
    const text=Buffer.from(result.source).toString();
    const key='async serialize(id, unchanged, options) {';
    assert.equal(text.split(key).length,2);
    return {...result,source:text.replace(key,key+'globalThis[Symbol.for("mokrew.verify.protect")]?.(id);')};
  }
  if(!url.endsWith('/growth.document.pdf/dist/format.js') || result.format!=='module') return result;
  const source=Buffer.from(result.source).toString();
  const needle='const bytes = compilePdfDocumentAst(plan.ast,';
  assert.equal(source.split(needle).length,2);
  const end=source.indexOf(';',source.indexOf(needle))+1;
  return {...result,source:source.slice(0,end)+'globalThis[Symbol.for("mokrew.verify.output-fault")]?.(bytes);'+source.slice(end)};
}});
after(()=>{delete globalThis[faultKey];hooks.deregister()});
const {setup,out,read,parse,sample,sha,save,engine}=await import('./support/runtime.mjs');

test('PDF-K-153 view, print, read-only, locked geometry and contents have independent effects',()=>setup(async({send,open,tool,query})=>{
  const fixture='pdf-ui-locked-annotations-20261211.pdf';
  const {id,path}=await open(fixture);
  const view=async(id,params={})=>(await send('document.preview',{id,page:1,...params})).content.pages[0];
  const annotations=()=>query(id,'annotations');
  const before=await annotations();
  const list=before.items.map(i=>i.annotation);
  assert.deepEqual(list.map(i=>i.flags),[132,516,4]);
  const visible=await view(id);
  const hidden=await view(id,{hideReview:true});
  assert.equal(visible.annotations.length,3);
  assert.equal(hidden.annotations.length,0);
  assert.notDeepEqual(visible.renderOps,hidden.renderOps);
  assert.deepEqual(await view(id),visible);
  assert.equal((await view(id,{print:true,hideReview:true})).annotations.length,3);
  const commands=[
    ['moveAnnotation',0,{x:90,y:190},/批注已锁定/u],
    ['deleteAnnotation',0,{},/批注已锁定/u],
    ['updateFreeTextAnnotation',1,{text:'Denied'},/内容已锁定/u],
    ['setAnnotationFlags',1,{flags:4},/内容已锁定/u],
  ];
  const apply=async(actor,operation,index,params)=>{
    const args={id,revision:(await send('document.status',{id})).revision,
      edit:{operation,annotationId:list[index].id,pageNumber:1,...params}};
    return actor==='user' ? send('document.pdfEdit',args) : tool('document_edit',args);
  };
  for (const actor of ['agent','user']) {
    for (const [op,n,params,re] of commands) await assert.rejects(apply(actor,op,n,params),re);
  }
  assert.deepEqual(await annotations(),before);
  assert.equal((await send('document.status',{id})).cursor,0);
  await apply('agent','moveAnnotation',1,{x:55,y:100});
  const moved=await annotations();
  assert.equal(moved.items[1].annotation.contents,list[1].contents);
  assert.equal(moved.items[1].annotation.rect[0],55);
  await apply('user','setAnnotationFlags',2,{flags:64});
  for (const actor of ['user','agent']) await assert.rejects(apply(actor,'moveAnnotation',2,{x:90,y:190}),/只读/u);
  assert.equal((await view(id)).annotations.length,3);
  const printed=(await view(id,{print:true})).annotations;
  assert.deepEqual(printed.map(i=>i.id),list.slice(0,2).map(i=>i.id));
  const current=(await annotations()).items;
  for(const direction of ['undo','undo','redo','redo']) {
    await send('document.command',{id,direction});
    if ((await send('document.status',{id})).cursor===0) assert.deepEqual((await annotations()).items,before.items);
  }
  assert.deepEqual((await annotations()).items,current);
  assert.deepEqual(readFileSync(path),sample(fixture));
  await send('document.save',{id});
  const bytes=readFileSync(path);
  const saved=read(parse(bytes),{scope:'annotations'});
  assert.deepEqual(saved.items.map(i=>i.annotation),current.map(i=>i.annotation));
  writeFileSync(join(out,'review-flags.pdf'),bytes);
  save('review',{fixture,before:list,after:saved.items,printed:printed.map(i=>i.id),output:sha(bytes)});
}));

test('PDF-K-191/193/200 only the verified redacted output is available in a separate workspace and session',()=>setup(async({root,runtime,send,open,query})=>{
  const fixture='pdf-26-native-removal-and-revisions.pdf';
  const {id,path}=await open(fixture);
  const options=async id=>(await send('document.preview',{id,view:'text-redaction-options'})).content;
  const preview=async(id,view,markIds)=>(await send('document.preview',{id,view,markIds})).content;
  const before=await query(id,'text',{limit:1});
  assert.ok(before.nextCursor);
  assert.ok(JSON.stringify((await query(id,'text')).items).includes('SECRET MID-26'));
  const {marks}=await options(id);
  const selected=marks.slice(0,2).map(i=>i.id);
  const status=()=>send('document.status',{id});
  const edit=async(id,edit)=>send('document.pdfEdit',{id,revision:(await send('document.status',{id})).revision,edit});
  const initial=await status();
  const blocked=ids=>preview(id,'text-redacted-copy',ids);
  await assert.rejects(blocked([...selected,marks[2].id]),/graphic|image|remov/u);
  await assert.rejects(blocked([selected[0],selected[0]]),/current PDF redaction marks/u);
  await edit(id,{operation:'deleteAnnotation',pageNumber:marks[0].page,annotationId:marks[0].annotationId});
  assert.equal((await options(id)).marks.length,marks.length-1);
  assert.ok(JSON.stringify((await query(id,'text')).items).includes('SECRET MID-26'));
  await assert.rejects(blocked([selected[1]]),/版本已变更/u);
  for(const direction of ['undo','redo','undo']) {
    await send('document.command',{id,direction});
    assert.equal((await options(id)).marks.length,marks.length-(direction==='redo'?1:0));
  }
  const current=(await options(id)).marks.slice(0,2).map(i=>i.id);
  const planned=await preview(id,'redaction-plan',current);
  assert.equal(planned.stage,'planned');
  assert.ok(!planned.base64 && planned.coverage.every(item=>item.glyphHits>0));
  assert.ok(planned.scope.outsideScope.includes('attachments'));
  const service=runtime.tree.startById('mokrew.documents');
  const pending=await status();
  const snapshot=await query(id,'text',{limit:1});
  const history=structuredClone(service.history(service.get(id)));
  const request={view:'text-redacted-copy',markIds:current};
  const abort=new AbortController();
  let attempts=0;
  globalThis[faultKey]=()=>{attempts++;abort.abort()};
  await assert.rejects(service.preview(id,request,abort.signal),{name:'AbortError'});
  globalThis[faultKey]=bytes=>{
    attempts++;
    const index=bytes.indexOf('LEFT SURVIVES');
    assert.ok(index>0);
    bytes[index]=88;
  };
  await assert.rejects(service.preview(id,request),/编译结果与计划不一致/u);
  delete globalThis[faultKey];
  assert.equal(attempts,2);
  assert.deepEqual(readFileSync(path),sample(fixture));
  const report=await preview(id,'text-redacted-copy',current);
  assert.equal(report.stage,'compiled-and-reopened');
  const bytes=Buffer.from(report.base64,'base64');
  assert.equal(report.digest,sha(bytes));
  const now=await status();
  assert.equal(now.cursor,initial.cursor);
  assert.equal(now.dirty,initial.dirty);
  for(const key of ['id','path','revision','cursor','version']) assert.equal(now[key],pending[key]);
  assert.equal((await query(id,'text',{limit:1})).snapshot,snapshot.snapshot);
  assert.deepEqual(service.history(service.get(id)),history);
  assert.deepEqual(readFileSync(path),sample(fixture));
  const isolated=join(root,'release');
  mkdirSync(isolated);
  const copy=join(isolated,'release.pdf');
  writeFileSync(copy,bytes);
  const {id:workspace}=await runtime.dispatch('workspace.add',{path:isolated,name:'Release'});
  const {id:session}=await runtime.dispatch('session.new',{workspace,name:'Only release'});
  const {id:other}=await runtime.dispatch('document.open',{path:copy,workspace,editor:true});
  const verify=async(digest,checks)=>(await runtime.dispatch('document.preview',{id:other,workspace,view:'redacted-copy-verification',digest,checks})).content;
  const proof=await verify(sha(bytes),report.checks);
  assert.ok(proof.contentMatches && proof.matches && proof.revisions===1);
  assert.equal((await verify(sha(sample(fixture)),report.checks)).matches,false);
  assert.equal((await verify(sha(bytes),report.checks.map(c=>({...c,rendered:'tampered'})))).contentMatches,false);
  const owner=runtime.tree.startById('mokrew.documents');
  const base=owner.context({workspace,session},new AbortController().signal);
  const context={...base,callId:'release-only',turnId:'release',session:{...base.session,
    turns:[{input:{references:[{kind:'document',documentId:other}]},steps:[]}]}};
  const {invokeInTurn}=await import('../document-agent-fixture.mjs');
  const call=(name,args)=>invokeInTurn(runtime,context,name,args);
  const agentRead=async args=>JSON.parse((await call('document_read',args)).text).content;
  const release=await agentRead({id:other,pdf:{scope:'text'}});
  assert.notEqual(release.documentId,before.documentId);
  assert.notEqual(release.snapshot,before.snapshot);
  assert.ok(JSON.stringify(release).includes('LEFT SURVIVES'));
  const denied=[];
  for(const [name,args] of [
    ['document_read',{id}],['document_render',{id,page:1}],
    ['document_open',{path}],['document_read',{path}],['document_render',{path,page:1}],
    ['document_read',{id:other,pdf:{scope:'text',limit:1,cursor:before.nextCursor}}],
    ['document_read',{id:other,pdf:{scope:'text',snapshot:before.snapshot}}],
    ['document_render',{id:other,page:1,snapshot:before.snapshot}],
  ]) {
    await assert.rejects(call(name,args),/引用|打开|工作区|快照|游标|失效/u);
    denied.push([name,Object.keys(args)]);
  }
  for(const scope of ['text','annotations','fields','paragraphs','search','attachments','overview']) {
    const value=await agentRead({id:other,pdf:{scope,...(scope==='search'?{query:'SECRET MID-26'}:{})}});
    assert.doesNotMatch(JSON.stringify(scope==='overview'?value:value.items),/SECRET MID-26|ARRAY SENSITIVE-26/u);
    if(scope==='search') assert.equal(value.items.length,0);
  }
  const layered='pdf-ui-118-hidden-visible-20261212-a9f3.pdf';
  const target=await open(layered);
  await edit(target.id,{operation:'addRedactAnnotation',pageNumber:1,x:109,y:147,width:126,height:57,text:'Marked'});
  const pick=(await options(target.id)).marks.map(m=>m.id);
  assert.equal(pick.length,1);
  await assert.rejects(preview(target.id,'content-redacted-copy',current),/版本已变更/u);
  const combined=await preview(target.id,'redaction-plan',pick);
  assert.equal(combined.coverage.length,1);
  assert.ok(combined.coverage[0].glyphHits>=20 && combined.coverage[0].pathPaints>=1);
  assert.ok(!combined.base64);
  const layeredResult=await preview(target.id,'content-redacted-copy',pick);
  assert.deepEqual(layeredResult.coverage,combined.coverage);
  assert.deepEqual(readFileSync(target.path),sample(layered));
  assert.deepEqual(readFileSync(path),sample(fixture));
  assert.deepEqual(readFileSync(copy),bytes);
  writeFileSync(join(out,'release.pdf'),bytes);
  writeFileSync(join(out,'combined.pdf'),Buffer.from(layeredResult.base64,'base64'));
  save('release',{fixture,interruptedAndRejected:attempts,source:sha(sample(fixture)),copy:sha(bytes),proof,denied,planned,layered,combined});
}));

test('PDF-K-011/021/153 encrypted AST requires authentication for every direct Agent scope',()=>{
  const ast=parse(sample('pdf-34-calibration-packet-protection.pdf'));
  assert.equal(ast.model.security.encrypted,true);
  for(const scope of ['overview','text','paragraphs','tables','fields','annotations','attachments','objects',
    'outline','search','diagnostics','page','content-stream','object','node','compilation','ocr-candidates','text-sources','selection']){
    assert.throws(()=>read(ast,{scope},{access:{copy:true,modify:true}}),/打开密码/);
  }
});

test('PDF-K-176/190/197 signed originals stop every incompatible rewrite before output',()=>setup(async({runtime,send,project,query})=>{
  const samples=['pdf-32-embedded-rfc3161-timestamp.pdf','comparison-30-certified-first-revision.pdf'];
  const receipts=[];
  for(const fixture of samples) {
    const path=join(project,fixture),original=sample(fixture);
    writeFileSync(path,original);
    const {id}=await send('document.open',{path,editor:true});
    const service=runtime.tree.startById('mokrew.documents');
    const source=await service.engine(service.get(id));
    const authorized=await query(id,'text',{page:1});
    assert.equal(authorized.origin.kind,'session');
    assert.ok(authorized.items.length>0 && authorized.items.every(run=>!run.editTarget));
    const before=await query(id,'compilation',{mode:'full'});
    assert.ok(!before.canCompile && before.blockers.some(item=>item.code==='signature'));
    const state=await send('document.status',{id});
    const blocked=[];
    assert.equal((await source.project(id,{view:'clean-copy-options'})).signatureImpact,'invalidated');
    for(const view of ['page-copy','clean-copy','conformance-copy','fast-web-copy','form-fields-copy','annotation-flatten-copy',
          'resource-cleanup-copy','redaction-plan','text-redacted-copy','content-redacted-copy']) {
      await assert.rejects(source.project(id,{view,pageNumbers:[1],profile:'4',fieldIds:['x'],markIds:['x']}),
        {code:'pdf-signature-rewrite',signatureImpact:'invalidated'});
      blocked.push(view);
    }
    const denied=join(project,'protected-'+fixture);
    await assert.rejects(send('document.pdfProtect',{id,path:denied,revision:state.revision,method:'password',
      permissions:['print'],encryptMetadata:true,userPassword:'temporary-user',ownerPassword:'temporary-owner'}),/invalidate a digital signature/u);
    assert.equal(existsSync(denied),false);
    blocked.push('document.pdfProtect');
    const after=await send('document.status',{id});
    for(const key of ['revision','cursor','dirty','version','path']) assert.equal(after[key],state[key]);
    assert.equal((await query(id,'compilation',{mode:'full'})).snapshot,before.snapshot);
    assert.deepEqual(readFileSync(path),original);
    receipts.push({fixture,signed:sha(original),blocked});
  }
  save('signed-output-rules',{receipts});
}));

test('PDF-K-016/031/179/181/182/183 password and certificate outputs use the dirty AST without serializing the original',()=>setup(async({runtime,send,open,query,project})=>{
  const {createPdfDocumentAst}=await engine('document/pdfDocumentAst');
  const {loadCertificateProtectedPdf,loadProtectedPdfForReading,summarizePdfAccess}=await engine('document/pdfDocumentAccess');
  const fixture='pdf-50-canal-native-links-bookmarks-and-text.pdf';
  const {id,path}=await open(fixture);
  const status=()=>send('document.status',{id});
  const before=await query(id,'text');
  const label='UPPER VIEW TIDE LOWER';
  await send('document.pdfEdit',{id,revision:(await status()).revision,
    edit:{operation:'replaceText',pageNumber:1,target:before.items[1].editTarget,text:label}});
  const changed=await status();
  const active=await query(id,'text');
  assert.equal(active.items[1].text,label);
  assert.ok(changed.dirty);
  const certificate=join(project,'alina.crt');
  writeFileSync(certificate,sample('certificate-85/alina.crt'));
  const userPassword='synthetic-reader-024';
  const ownerPassword='synthetic-test-owner-024';
  const evidence=[];
  const forbidden=Symbol.for('mokrew.verify.protect');
  const original=readFileSync(path);
  globalThis[forbidden]=current=>{
    if(current===id) throw new Error('Unexpected serialization of the PDF before protection');
  };
  try {
    for(const method of ['password','certificate']){
      const destination=join(project,method+'.pdf');
      const plan={id,path:destination,method,revision:changed.revision,permissions:['print','copy'],encryptMetadata:true,
        ...(method==='certificate'?{recipients:[certificate]}:{userPassword,ownerPassword})};
      await assert.rejects(send('document.pdfProtect',{...plan,revision:changed.revision-1}),/已变更/u);
      assert.ok(!existsSync(destination));
      const made=await send('document.pdfProtect',plan);
      assert.equal(made.path,destination);
      const bytes=readFileSync(destination);
      writeFileSync(join(out,'from-active-'+method+'.pdf'),bytes);
      assert.ok(!bytes.includes(Buffer.from(label)));
      const identity=person=>({bundle:sample('certificate-85/'+person+'.p12'),password:'synthetic-only-85'});
      if(method==='certificate'){
        await assert.rejects(loadCertificateProtectedPdf(bytes,identity('unrelated')),{code:'pdf-certificate-required'});
      } else {
        assert.throws(()=>loadProtectedPdfForReading(bytes,'wrong-test'),{code:'pdf-password-required'});
      }
      const model=method==='certificate'?await loadCertificateProtectedPdf(bytes,identity('alina')):
        loadProtectedPdfForReading(bytes,userPassword);
      const access=summarizePdfAccess(model);
      assert.equal(access.method,'AESV3');
      assert.equal(access.modify,false);
      const data=read(createPdfDocumentAst(model),{scope:'text',page:1});
      assert.ok(data.items.some(item=>item.text===label));
      assert.ok(data.items.every(item=>!item.editTarget));
      assert.deepEqual(await status(),changed);
      assert.deepEqual(readFileSync(path),original);
      assert.equal((await query(id,'text')).snapshot,active.snapshot);
      const unlock=async (wrong=false)=>{
        if(method==='password') return send('document.open',{path:destination,editor:true,password:wrong?'wrong-test':userPassword});
        const name=wrong?'unrelated':'alina',file=join(project,name+'.p12');
        writeFileSync(file,sample('certificate-85/'+name+'.p12'));
        return send('document.open',{path:destination,editor:true,recipientIdentityPath:file,recipientIdentityPassword:'synthetic-only-85'});
      };
      const code=method==='password'?'pdf-password-required':'pdf-certificate-required';
      await assert.rejects(unlock(true),{code});
      const opened=await unlock();
      const protectedId=opened.id;
      assert.equal((await unlock()).id,protectedId);
      await assert.rejects(unlock(true),{code});
      const checked=[];
      for (const scope of ['text','overview','page','paragraphs','outline','objects','annotations','fields','attachments','tables',
          'compilation','diagnostics','search']) {
        const view=await query(protectedId,scope,scope==='search'?{query:'VIEW'}:scope==='page'?{page:1}:{});
        assert.equal(view.origin.kind,'session');
        assert.equal(view.origin.dirty,false);
        assert.doesNotMatch(JSON.stringify(view),/synthetic-reader-|synthetic-test-owner-|synthetic-only-|PRIVATE KEY|BEGIN CERTIFICATE/u);
        if(scope==='text') {
          assert.ok(view.items.some(run=>run.text===label));
          assert.ok(view.items.every(run=>!run.editTarget));
        }
        checked.push(scope);
      }
      const entry=runtime.tree.startById('mokrew.documents');
      const file=entry.get(protectedId);
      if(method==='password') {
        assert.ok(file.password);
        entry.credentials.remove(file.password);
        await assert.rejects(query(protectedId,'text'),/打开密码/);
        assert.equal(entry.engines.has(protectedId),false);
        assert.equal((await unlock()).id,protectedId);
        assert.ok((await query(protectedId,'text')).items.some(run=>run.text===label));
      }
      await send('document.discard',{id:protectedId});
      await assert.rejects(query(protectedId,'text'));
      evidence.push({method,bytes:bytes.length,digest:sha(bytes),permission:access.permissions,readOnly:true,
        checked,wrongBeforeAndAfter:true,expiredVault:method==='password',discarded:true});
    }
  } finally {delete globalThis[forbidden]}
  save('protected-sources',{fixture,source:sha(original),activeRevision:active.revision,evidence});
}));

test('PDF-K-050/182 idle access expires, and transcript persistence omits encrypted projections and calls',async t=>{
  const {resolve}=await import('node:path');
  const core=(pkg,file)=>installed(pkg+'/dist/'+file+'.js');
  const {PdfLiveAccess}=await core('growth.documents','pdf-live-access');
  const {packTurn,unpackTurn}=await core('storage','conversation-content');
  const ref='demo-pdf',secret='TEMP-CITY-029';
  const subset={kind:'document',documentId:ref,anchor:{format:'pdf',page:1},revision:0,excerpt:secret,transientPdf:true};
  const input={source:{kind:'user'},text:'Show page one',references:[subset],prompt:'Show page one '+secret};
  const calls=['document_read','document_edit','document_edit'].map((name,i)=>({id:String(i),name,
    input:{id:ref,edit:{text:secret}},result:i===2?undefined:{ok:true,text:secret,value:{text:secret},transientPdf:true}}));
  const packed=packTurn({input,steps:[{kind:'assistant',tools:calls}]},()=>assert.fail('unexpected persistent conversation blob'),new Set([ref]));
  assert.ok(!JSON.stringify(packed).includes(secret));
  const restored=unpackTurn(JSON.parse(JSON.stringify(packed)),value=>value);
  assert.ok(!JSON.stringify(restored).includes(secret));
  assert.equal(restored.input.references[0].documentId,ref);
  assert.equal(input.references[0].excerpt,secret);
  assert.equal(calls[2].input.edit.text,secret);
  t.mock.timers.enable({apis:['setTimeout']});
  let expired=0;
  const ttl=30*60_000;
  const binding=new PdfLiveAccess(ref,secret,undefined,()=>{expired++;binding.close()});
  t.mock.timers.tick(ttl-1);
  binding.check(undefined,undefined,()=>secret);
  t.mock.timers.tick(ttl-1);
  assert.equal(expired,0);
  t.mock.timers.tick(2);
  assert.equal(expired,1);
  assert.ok(binding.signal.aborted);
  t.mock.timers.tick(ttl);
  assert.equal(expired,1);
  save('idle-expiry',{ttl,expired,activityRenewed:true,redactedCalls:calls.length,referenceExcerptsStored:0});
});
