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
import {certification, certifyFiles} from './support/certification.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fixtures,engine,sample,sha,save,out,read} from './support/runtime.mjs';

test("Classic tables, streams, hybrids, protected and signed updates retain their original prefixes", async () => {
  const {createPdf2DocumentSession:open,openPdf2CertifiedSession:certify}=await engine('editing/pdfDocumentSession');
  const {inspectPdfSignatures:inspect,openPdfSignedRevision:historical}=await engine('document/pdfSignatureInspection');
  const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
  const {name,trust}=certification('fill');
  certifyFiles('writer-fixtures','prepare',fixtures,name,out);
  const inputs=JSON.parse(readFileSync(join(out,'writer-inputs.json')));
  const report={build:buildId(),inputs,accepted:[],signedEdits:[]};
  const edited='LOCAL TEST 418 PAGE 1';
  const rows=ast=>read(ast,{scope:'text',page:1,lastPage:1}).items;
  function change(doc){
    const [line]=rows(doc.ast());
    assert.equal(line.text,'LOCAL TEST 417 PAGE 1');
    return {operation:'replaceText',pageNumber:1,target:line.editTarget,text:edited};
  }
  function saveCopy(doc,base,plan,file){
    assert.equal(plan.canCompile,true);
    assert.equal(plan.strategy,'incremental');
    assert.equal(plan.preservePrefix,true);
    const path=join(out,file);
    writeFileSync(path,doc.save());
    const bytes=readFileSync(path);
    assert.ok(bytes.length>base.length&&bytes.subarray(0,base.length).equals(base));
    return bytes;
  }
  for(const [label,{file,sha:digest}] of Object.entries(inputs)){
    const bytes=sample(file);assert.equal(sha(bytes),digest);
    if(label==='certified')continue;
    const options=label==='protected'?{password:'Owner for local QA only'}:{};
    const doc=open(file,bytes,options),root=doc.ast();
    const sections=root.model.xref.revisions[0].sections.map(v=>[v.kind,v.source.kind]);
    assert.deepEqual(sections,label==='hybrid'?[['table','startxref'],['stream','hybrid-reference']]:
      [[label==='stream'?'stream':'table','startxref']]);
    doc.apply(change(doc));
    assert.equal(rows(doc.ast())[0].text,edited);
    assert.ok(doc.undo());assert.equal(doc.ast(),root);
    assert.ok(doc.redo());
    const ordinary=plan(doc.ast(),undefined,'save');
    const copy=plan(doc.ast(),'full','copy');
    assert.equal(copy.canCompile,label!=='protected');
    if(label==='protected')assert.ok(copy.blockers.some(v=>v.code==='encryption'));
    const dest=label+'-edited.pdf';
    const saved=saveCopy(doc,bytes,ordinary,dest);doc.close();
    const cold=open(file,saved,options);
    assert.equal(rows(cold.ast())[0].text,edited);
    assert.equal(cold.ast().model.xref.revisions.length,2);
    assert.equal(cold.ast().model.xref.revisions[1].startOffset,ordinary.previousXref);
    assert.equal(cold.ast().model.security.encrypted,label==='protected');
    report.accepted.push({file:dest,label,sections,ordinary,copy,sha:sha(saved)});
    cold.close();
  }
  const initial=sample(inputs.certified.file);
  const fields=ast=>read(ast,{scope:'fields',limit:10}).items.find(v=>v.name==='Approved');
  let previous=initial;
  for(const [index,value]of ['Yes','Off','Yes'].entries()){
    const doc=await certify(inputs.certified.file,previous,trust);
    assert.ok(doc);
    const ast=doc.ast(),before=doc.state();
    assert.equal(sha(ast.baseModel.originalBytes),sha(previous));
    const widget=fields(ast);
    assert.equal(widget.value,index===1?'Yes':'Off');
    assert.throws(()=>doc.apply(change(doc)),{code:'PDF_CERTIFICATION_DENIED'});
    const copy=plan(ast,'full','copy');
    assert.ok(!copy.canCompile && copy.blockers.some(v=>v.code==='signature'));
    assert.equal(doc.ast(),ast);assert.deepEqual(doc.state(),before);
    doc.apply({operation:'setFormFieldValue',fieldName:'Approved',value});
    assert.ok(doc.undo());assert.equal(doc.ast(),ast);assert.ok(doc.redo());
    const pick=plan(doc.ast());
    const file='signed-'+(index+1)+'.pdf';
    const next=saveCopy(doc,previous,pick,file);doc.close();
    const cold=await certify(inputs.certified.file,next,trust);assert.ok(cold);
    const after=cold.ast();
    assert.equal(fields(after).id,widget.id);assert.equal(fields(after).value,value);
    assert.equal(after.model.xref.revisions.length,index+2);
    const [row]=(await inspect(after.model,trust)).entries;
    assert.deepEqual([row.integrity,row.trust,row.permission,row.revision,row.laterRevisions],
      ['valid','trusted',2,1,index+1]);
    const signed=await historical(after.model,row.reference,1);
    assert.equal(sha(signed.model.originalBytes),sha(initial));
    assert.equal(row.byteRange[2]+row.byteRange[3],initial.length);
    report.signedEdits.push({file,sha:sha(next),base:sha(previous),approved:value,field:widget.id,
      pick,deniedRewrite:copy.blockers,signature:row.revision,later:row.laterRevisions,
      byteRange:row.byteRange,state:row.changeScope.status,body:'denied'});
    cold.close();previous=next;
  }
  for(const spec of Object.values(inputs))assert.equal(sha(sample(spec.file)),spec.sha);
  save('writers',report);
  certifyFiles('writer-fixtures','verify',fixtures,name,out);
});
