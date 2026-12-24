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
import {certification} from './support/certification.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,existsSync} from 'node:fs';
import {join} from 'node:path';
import {openssl} from './support/identity.mjs';
import {execFileSync} from 'node:child_process';
import {engine,sample,sha,read,parse,compile,out,save} from './support/runtime.mjs';

test("Annotation permissions limit rewrites and preserve the original signed revision through edits and undo", async () => {
  const {openPdf2CertifiedAnnotationSession:open}=await engine('editing/pdfDocumentSession');
  const {inspectPdfSignatures:inspect,openPdfSignedRevision:signed}=await engine('document/pdfSignatureInspection');
  const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
  const {derContents}=await engine('document/pdfSignatureAsn1');
  const {pdfSignatureCoverage:coverage}=await engine('document/pdfSignatureCoverage');
  const {name,trust,file:ca,bytes:input}=certification('annotation');
  const digest=sha(input),history=[],blockers=[],outputs=[];
  const identity=async(bytes,label,count,pages)=>{
    const ast=parse(bytes);
    const [row]=(await inspect(ast.model,trust)).entries;
    assert.equal(ast.model.getPages().length,2);
    assert.deepEqual([row.integrity,row.trust,row.permission,row.revision,row.laterRevisions],['valid','trusted',3,1,count]);
    assert.equal(row.changeScope.status,count?'permitted-annotations':'unchanged');
    if(count)assert.deepEqual([...row.changeScope.pages].sort(),pages);
    const historical=await signed(ast.model,row.reference,row.revision);
    assert.equal(sha(historical.model.originalBytes),digest);
    const signedRange=coverage(ast.model,row.reference,row.byteRange);
    assert.equal(signedRange.end,input.length);
    const [a,b,c,d]=signedRange.byteRange;
    assert.equal(a,0);assert.equal(c+d,input.length);
    const data=Buffer.concat([bytes.subarray(a,b),bytes.subarray(c,c+d)]);
    const der=derContents(signedRange.contents);
    const path=ext=>join(out,label+ext);
    writeFileSync(path('.der'),der);writeFileSync(path('.payload'),data);
    execFileSync(openssl,
      ['cms','-verify','-binary','-inform','DER','-in',path('.der'),'-content',path('.payload'),'-CAfile',ca,
       '-purpose','any','-out',path('.verified')],{stdio:'pipe'});
    assert.deepEqual(readFileSync(path('.verified')),data);
    outputs.push({label,fileRevision:ast.model.xref.revisions.length,signatureRevision:row.revision,later:row.laterRevisions,
      range:row.byteRange,scope:row.changeScope,output:sha(bytes),covered:digest,bytes:bytes.length,verified:sha(data)});
  };
  const ink=(page,dy)=>({operation:'addInkAnnotation',pageNumber:page,
    inkList:[[87,210+dy,116,231+dy,150,203+dy,170,236+dy]],width:4,color:[.75,.2,.1],text:'Review '+dy});
  const capture=(doc,label)=>{
    const ast=doc.ast(),policy=plan(ast);
    const line={label,base:sha(ast.baseModel.originalBytes),fileRevision:ast.baseModel.xref.revisions.length,
      signatureRevision:1,undo:doc.cursor,clean:doc.cleanCursor,content:ast.revision,
      counts:ast.model.getPages().map(p=>ast.model.resolve(p.dict.entries.Annots)?.length??0),
      changes:policy.objects.map(item=>item.key),strategy:policy.strategy,canCompile:policy.canCompile};
    history.push(line);return line;
  };
  const forbidden=(doc,label)=>{
    const base=doc.ast(),state=doc.state(),text=read(base,{scope:'text',page:1}).items[0];
    const blocked=[
      {operation:'movePage',pageNumber:2,position:1},{operation:'deletePage',pageNumber:2},
      {operation:'replaceText',pageNumber:1,target:text.editTarget,text:'Changed'},
    ];
    for(const edit of blocked){
      const {operation,...args}=edit;
      for(const cmd of [edit,{kind:'pdf.'+operation,...args},{operation:'batch',edits:[ink(1,1),edit]}]){
        assert.throws(()=>doc.apply(cmd),error=>{
          blockers.push({label,operation,via:cmd.kind??cmd.operation,reason:error.message});
          return /认证签名/u.test(error.message);
        });
        assert.equal(doc.ast(),base);assert.deepEqual(doc.state(),state);
      }
    }
    for(const purpose of ['save','copy','remove-content']){
      const blocked=plan(base,'full',purpose);
      assert.ok(!blocked.canCompile&&blocked.blockers.some(b=>b.code==='signature'));
      const path=join(out,'rejected-'+purpose+'.pdf');
      assert.throws(()=>writeFileSync(path,compile(base,{mode:'full'})),{code:'signature'});
      assert.ok(!existsSync(path));
      blockers.push({label,operation:'full',purpose,reason:blocked.blockers});
      assert.equal(doc.ast(),base);assert.deepEqual(doc.state(),state);
    }
  };
  const reopen=async buffer=>{
    const doc=await open(name,buffer,trust);
    assert.ok(doc?.certifiedAnnotationsOnly);
    return doc;
  };
  const store=async(doc,original,label,count,pages)=>{
    const path=join(out,label+'.pdf');
    assert.equal(plan(doc.ast()).strategy,'incremental');
    writeFileSync(path,doc.save());doc.close();
    const bytes=readFileSync(path);
    assert.deepEqual(bytes.subarray(0,original.length),original);
    await identity(bytes,label,count,pages);
    return {doc:await reopen(bytes),bytes};
  };
  await identity(input,'source',0,[]);
  const doc=await reopen(input);
  capture(doc,'source');
  forbidden(doc,'initial');
  doc.apply(ink(1,0));const old=capture(doc,'first');
  assert.ok(doc.undo());assert.deepEqual(Buffer.from(doc.serialize()),input);
  assert.ok(doc.redo());assert.deepEqual(capture(doc,'again'),{...old,label:'again'});
  const first=await store(doc,input,'first',1,[1]);
  const next=first.doc;
  const initial=capture(next,'cold');
  assert.equal(initial.fileRevision,2);
  assert.deepEqual([initial.undo,initial.content],[0,0]);
  forbidden(next,'appended');
  next.apply(ink(2,50));const a=capture(next,'A');
  next.apply(ink(1,100));const b=capture(next,'B');
  forbidden(next,'changed');
  for(const [undo,expected,label]of [[true,a,'undo-B'],[true,initial,'undo-A'],[false,a,'redo-A'],[false,b,'redo-B']]){
    assert.ok(undo?next.undo():next.redo());
    assert.deepEqual(capture(next,label),{...expected,label});
  }
  assert.ok(next.undo());next.apply(ink(2,150));
  const branch=capture(next,'branch');
  assert.equal(branch.undo,b.undo);
  assert.ok(branch.content>b.content);
  assert.equal(branch.fileRevision,b.fileRevision);
  assert.equal(branch.signatureRevision,b.signatureRevision);
  assert.notDeepEqual(branch.counts,b.counts);
  assert.ok(!next.redo());assert.ok(next.undo());assert.ok(next.redo());
  const final=await store(next,first.bytes,'branch',2,[1,2]);
  const cold=capture(final.doc,'final');
  assert.deepEqual(cold.counts,branch.counts);
  assert.equal(cold.fileRevision,3);assert.equal(cold.content,0);assert.equal(cold.undo,0);
  final.doc.close();
  assert.equal(sha(sample(name)),digest);
  save('history',{name,build:buildId(),original:digest,history,blockers,outputs});
});
