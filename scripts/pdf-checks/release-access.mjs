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
import {test} from 'node:test';
import {buildId} from '../document-check.mjs';
import {invokeInTurn} from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {writeFileSync,readFileSync} from 'node:fs';
import {out,read,parse,sample,save,sha,engine,setup} from './support/runtime.mjs';

test("Remove selected metadata and attachments from a reopened redacted document and read its public copy", async () => {
  const {pdfCleanCopyOptions:options,createPdfCleanCopy:clean}=await engine('editing/pdfCleanCopy');
  const dir=process.env.MOKREW_PDF_REDACTION_DIR;
  assert.ok(dir,'Set MOKREW_PDF_REDACTION_DIR to verified PDF redaction outputs');
  const report=JSON.parse(readFileSync(join(dir,'cold.json')));
  const build=buildId();
  assert.equal(report.build,build);
  const result=report.files.find(t=>t.source.startsWith('pdf-26-'));
  const source=sample(result.source),redacted=readFileSync(join(dir,result.file));
  assert.equal(result.original,sha(source));
  assert.equal(result.sha,sha(redacted));
  const before=parse(source),copy=parse(redacted);
  assert.equal(before.model.xref.revisions.length,2);
  assert.equal(copy.model.xref.revisions.length,1);
  const choices=options(copy);
  const rows=read(copy,{scope:'attachments'}).items;
  assert.equal(rows.length,3);
  assert.ok(choices.xmp&&choices.metadataKeys.includes('PrivateMemo'));
  const selection={metadataKeys:choices.metadataKeys,attachmentIds:choices.attachments.map(a=>a.id),xmp:true,scopes:[]};
  const {bytes,coverage}=clean(copy,selection);
  assert.ok(coverage.verified);
  const cold=parse(bytes);
  assert.equal(cold.model.xref.revisions.length,1);
  assert.equal(cold.model.objectReferences.unresolved.length,0);
  assert.deepEqual(read(cold,{scope:'attachments'}).items,[]);
  assert.deepEqual(options(cold).metadataKeys,[]);
  assert.equal(options(cold).xmp,false);
  const removed=[...result.absent,...rows.map(a=>a.filename),'PrivateMemo'];
  const cleanText=text=>{
    for(const term of removed)assert.ok(!text.includes(term),'retained '+term);
  };
  const evidence={build,source:result.original,redacted:result.sha,removed,coverage,selection,delivered:sha(bytes),
    blocked:[],scopes:{},renders:[],queries:[]};
  writeFileSync(join(out,'released.pdf'),bytes);
  await setup(async({runtime,workspace,open,send,project})=>{
    const original=await open(result.source);
    const path=join(project,'released.pdf');
    writeFileSync(path,bytes);
    const {id}=await send('document.open',{path,editor:true});
    assert.notEqual(original.id,id);
    const {id:session}=await send('session.new',{name:'Read released copy'});
    const owner=runtime.tree.startById('mokrew.documents');
    const base=owner.context({workspace,session},new AbortController().signal);
    const task={...base,callId:'release-copy',turnId:'copy-only',session:{...base.session,
      turns:[{input:{references:[{kind:'document',documentId:id}]},steps:[]}]}};
    const run=(name,input)=>invokeInTurn(runtime,task,name,input);
    const agent=async(scope,params={})=>{
      const value=JSON.parse((await run('document_read',{id,pdf:{scope,...params}})).text).content;
      assert.equal(value.documentId,id);
      assert.equal(value.revision,0);
      assert.equal(value.origin.kind,'session');
      assert.equal(value.scope,scope);
      cleanText(JSON.stringify(value.items??[]));
      return value;
    };
    const blocked=async(label,run,why)=>{
      await assert.rejects(run,error=>{
        evidence.blocked.push({label,code:error.code,reason:error.message});
        return why.test(error.message);
      });
    };
    await blocked('original-text',()=>run('document_read',{id:original.id,pdf:{scope:'text'}}),/引用|打开/);
    await blocked('original-page',()=>run('document_render',{id:original.id,page:1}),/引用|打开/);
    for(const scope of ['overview','text','attachments','outline','fields','annotations','signatures','layers','diagnostics','compilation']){
      const answer=await agent(scope);
      if(scope==='attachments')assert.deepEqual(answer.items,[]);
      if(scope==='overview')assert.equal(answer.syntax.revisionCount,1);
      if(scope==='text')assert.ok(answer.items.some(row=>row.text.includes('LEFT SURVIVES')));
      evidence.scopes[scope]={documentId:id,revision:answer.revision,snapshot:answer.snapshot,count:answer.items?.length};
    }
    for(const query of [...removed,'LEFT SURVIVES']){
      const content=await agent('search',{query});
      const view=(await send('document.preview',{id,view:'search',query})).content;
      const hits=content.items.length,uiHits=view.matches.length;
      if(query==='LEFT SURVIVES')assert.ok(hits&&uiHits);
      else assert.ok(hits===0&&uiHits===0);
      evidence.queries.push({query,hits,uiHits});
    }
    const active=owner.get(id);
    assert.deepEqual(owner.history(active),[]);
    assert.equal(active.cursor,0);
    const {cursor,dirty,historyNode}=await send('document.status',{id});
    evidence.history={cursor,dirty,historyNode,fileRevisions:cold.model.xref.revisions.length};
    assert.equal(cursor,0);assert.equal(dirty,false);
    const control=(await send('document.preview',{id:original.id,view:'search',query:'ARRAY SENSITIVE-26'})).content;
    assert.ok(control.matches.length);
    evidence.originalMatches=control.matches.length;
    const answer=await agent('overview');
    for(let page=1;page<=3;page++){
      const image=await run('document_render',{id,page});
      const data=runtime.resources.bytes(image.resources[0]);
      assert.equal(data.subarray(1,4).toString(),'PNG');
      const name='agent-'+page+'.png';
      writeFileSync(join(out,name),data);
      evidence.renders.push({page,name,digest:sha(data)});
      await blocked('no-embedded-thumbnail-'+page,()=>send('document.preview',{id,view:'page-thumbnail',page}),/缩略图/);
    }
    task.session.turns=[];
    await blocked('revoked',()=>run('document_read',{id,pdf:{scope:'overview'}}),/引用|打开/);
    assert.ok(answer.snapshot);
    assert.equal(sha(readFileSync(original.path)),result.original);
    assert.equal(sha(readFileSync(path)),evidence.delivered);
  });
  save('access',evidence);
});
