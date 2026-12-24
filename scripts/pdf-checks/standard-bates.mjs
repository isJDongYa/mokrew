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
import {installed, packageFile} from '../document-check.mjs';
import {witness} from './support/standard-sources.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {writeFileSync, readFileSync} from 'node:fs';
import {join} from 'node:path';
import {engine, sample, out, save, sha, compile} from './support/runtime.mjs';
import {apply, strict, ref, entries, dict, name, obj, patch} from './support/standard-session.mjs';
const {readPdfDocumentBuffer:view}=await engine('pdfEngine');
const {readPdfAstContentStream:content,replacePdfContentStreamAstNodes:replace}=await engine('document/pdfDocumentAst');
const {parsePdfContentStreamAst:program}=await engine('content/pdfContentStream');
const {decodePdfEmbeddedStreamData:decode}=await engine('filters/pdfEmbeddedStreamData');
const {createPdfIncrementalUpdate:forge}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const file='arlington-v002-bates/pdf17-ext3-dispatch-bates-artifacts.pdf',input=sample(file),source=strict(input);
const ref5=ref(5),stream=source.model.resolve(ref5),raw=decode(source.model.objects,stream).toString('latin1');
const initial=(await view(file,input)).pages;
assert.deepEqual(initial.map(page=>page.markedContent.at(-1).bates),[
  {format:'string',numbers:['RIVER-000107']},{format:'array',numbers:['RIVER-000108','REVIEW-000002']}]);
const results=[];
for(const [label,substitute,expected,error] of [
  ['new-list','/Contents [(S-1) <FEFF4E2D6587>]',{format:'array',numbers:['S-1','中文']}],
  ['omitted','',{format:'absent',numbers:[]}],
  ['wrong-type','/Contents false',undefined,'contents'],
  ['wrong-member','/Contents [(First) 3]',undefined,'contents'],
  ['wrong-placement','/Contents (S-1)',undefined,'pagination'],
  ['no-declaration','/Contents (S-1)',undefined,'version'],
  ['wrong-level','/Contents (S-1)',undefined,'version'],
  ['named','/Contents (S-1)',{format:'string',numbers:['S-1']}],
]) {
  let text=raw.replace('/Contents (RIVER-000107)',substitute);
  const objects=[];
  if(label==='wrong-placement')text=text.replace('/Type /Pagination /Subtype /BatesN','/Type /BatesN /Subtype /Footer');
  if(label==='no-declaration'||label==='wrong-level') {
    const cat={...entries(source,1)};
    if(label==='no-declaration')delete cat.Extensions;
    else cat.Extensions=dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:1})});
    objects.push(obj(1,dict(cat)));
  }
  if(label==='named'){
    text=text.replace(/\/Artifact << .*? >> BDC/u,'/Artifact /Serial BDC');
    objects.push(patch(source,3,{Resources:dict({...entries(source,3).Resources.entries,Properties:dict({Serial:ref(59)})})}),
      obj(59,dict({Type:name('Pagination'),Subtype:name('BatesN'),Contents:ref(60)})),obj(60,'S-1'));
  }
  assert.notEqual(raw,text);
  const data=Buffer.from(text,'latin1');
  const updated=replace(content(source,ref5),program(data).nodes);
  const mutation={contentStreams:[{ref:ref5,ast:updated}],objects};
  let actual;
  if(error) {
    const code='pdf-bates.'+error;
    assert.throws(()=>apply(source,mutation),e=>e.code===code&&e.operatorIndex===13);
    actual=forge(source.model,{objects:[...objects,obj(5,{kind:'stream',dict:dict({}),data})]});
  } else actual=compile(apply(source,mutation));
  const path=join(out,label+'.pdf');
  writeFileSync(path,actual);
  const bytes=readFileSync(path),d=strict(bytes);
  const page=(await view(path,bytes)).pages[0];
  const record=page.markedContent.find(m=>m.bates);
  assert.deepEqual(record.bates,error?{error:'pdf-bates.'+error}:expected);
  assert.equal(record.operationIndex,13);
  assert.equal(record.artifact,true);
  assert.equal(entries(d,10).A,undefined);
  const same=compile(d);
  assert.deepEqual(same,bytes);
  execFileSync(process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf'),['--check',path]);
  results.push({label,version:d.source.effectiveVersion,digest:sha(bytes),record,editorRejected:!!error,
    stream:d.objectNodes.get('5 0').source,operation:content(d,ref5).nodes[13].sourceSpan});
}
const other=strict(witness('F128'));
const misplaced=forge(other.model,{objects:[patch(other,28,{A:dict({...entries(other,28).A.entries,Contents:'Private-42'})})]});
const misplacedAst=strict(misplaced);
const preserved=compile(apply(misplacedAst,{objects:[patch(misplacedAst,28,{T:'Preserve private data'})]}));
writeFileSync(join(out,'private.pdf'),preserved);
assert.equal(entries(strict(preserved),28).A.entries.Contents,'Private-42');
assert.equal((await view('private.pdf',preserved)).pages.some(p=>p.markedContent.some(m=>m.bates)),false);
assert.equal(sha(sample(file)),sha(input));
save('S16-063',{file,sha:sha(input),privatePreservation:sha(preserved),results});
console.log(results.length,'pagination artifact cases verified');
