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
import {desktopOutputs} from './support/desktop-outputs.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {fixtures,engine,sample,parse,sha,save} from './support/runtime.mjs';

test("Certified fill results reject unsigned changes and forbidden editing routes", async () => {
  const {openPdf2CertifiedSession:open,openPdf2CertifiedAnnotationSession:review}=await engine('editing/pdfDocumentSession');
  const {inspectPdfSignatures:inspect}=await engine('document/pdfSignatureInspection');
  const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
  const {name,trust,file,bytes:source}=certification('fill');
  const folder=desktopOutputs('certifiedFill');
  const report=JSON.parse(readFileSync(join(folder,'certification.json')));
  assert.equal(report.name,name);
  assert.equal(report.build,buildId());
  assert.equal(sha(source),report.source);

  assert.equal(await review(name,source,trust),undefined);
  assert.equal(await open(name,source,{trustAnchors:[]}),undefined);
  const restricted=await open(name,source,trust);
  assert.ok(restricted && !restricted.certifiedAnnotationsOnly);
  const initial=restricted.ast(),state=restricted.state();
  const allowed={kind:'pdf.setFormFieldValue',fieldName:'Approved',value:'Yes'};
  const forbidden=[
    {kind:'pdf.setFormFieldValue',fieldName:'Offline review',value:'Yes'},
    {...allowed,value:'Unknown'},
    {kind:'pdf.addTextAnnotation',pageNumber:1,x:77,y:80,text:'note'},
    {kind:'pdf.rotatePage',pageNumber:2,rotation:90},
    {kind:'pdf.appendText',pageNumber:1,x:20,y:30,text:'outside'},
  ];
  const blocked=[];
  for(const operation of forbidden){
    for(const command of [operation,{kind:'document.batch',commands:[allowed,operation]}]){
      assert.throws(()=>restricted.apply(command),error=>{
        blocked.push({operation:operation.kind,via:command.kind,reason:error.message});
        return operation.value==='Unknown'?/appearance state/u.test(error.message):error.code==='PDF_CERTIFICATION_DENIED';
      });
      assert.equal(restricted.ast(),initial);
      assert.deepEqual(restricted.state(),state);
    }
  }
  assert.equal(plan(initial,'full','save').canCompile,false);
  restricted.close();
  const bytes=readFileSync(join(folder,'filled-0.pdf')),changes=[];
  for(const [target,replacement] of [['/AS /Yes','/AS /Off'],['/F 4','/F 0'],['52 580','62 580'],['/V /Yes /AS /Yes','/V /Bad /AS /Bad']]){
    const changed=Buffer.from(bytes);
    const index=changed.indexOf(target,source.length);
    assert.ok(index>=source.length && target.length===replacement.length);
    changed.write(replacement,index,'latin1');
    const [row]=(await inspect(parse(changed).model,trust)).entries;
    assert.equal(row.integrity,'valid');
    assert.equal(row.changeScope.status,'inconclusive');
    assert.equal(await open(name,changed,trust),undefined);
    changes.push({target,replacement,integrity:row.integrity,scope:row.changeScope.status});
  }
  save('restrictions',{blocked,changes,untrusted:'read-only',completeRewrite:'blocked'});
});
