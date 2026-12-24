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
import { compile, engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { writeFileSync } from 'node:fs';
import { raster } from './support/raster.mjs';
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');

test('PDF-K-090 compare identical snapshot, exact font, missing font and a metric variant with the same name',async()=>{
  const name='pdf-87-native-replacement-font.pdf';
  const font=sample('font-87/HarborFixtureEditable.ttf');
  const variant=execFileSync(verifier,['-c',`import sys,io
from fontTools.ttLib import TTFont
f=TTFont(io.BytesIO(sys.stdin.buffer.read()),recalcTimestamp=False)
w,b=f['hmtx'].metrics['hanMiddle']
f['hmtx'].metrics['hanMiddle']=(w+70,b)
f.save(sys.stdout.buffer)`],{input:font});
  const s=open(name,sample(name));
  const target=read(s.ast(),{scope:'text'}).items[0].editTarget;
  s.apply({operation:'replaceTextWithFont',pageNumber:1,start:5,end:13,target,replacement:{fontBase64:font.toString('base64'),text:'中文'}});
  const ast=s.ast();
  const embedded=read(ast,{scope:'text',fontDiagnostics:true}).items.find(r=>r.text==='中文').fontDiagnostics;
  assert.equal(embedded.sha256,sha(font));
  const object=[...ast.model.objects.values()].find(o=>o.value?.entries?.FontFile2);
  const {FontFile2,...entries}=object.value.entries;
  const ref={kind:'ref',objectNumber:object.objectNumber,generationNumber:object.generationNumber};
  const detached=apply(ast,{objects:[{ref,value:{kind:'dict',entries}}]});
  const bytes=compile(detached,{mode:'full'});
  s.close();
  writeFileSync(join(out,'external-font.pdf'),bytes);
  const cases={};
  for (const [kind,file] of [['exact',font],['absent',null],['sameName',variant],['damaged',Buffer.from('bad font')]]) {
    const path='/isolated-test-fonts/'+kind+'.ttf';
    const fs={existsSync:p=>!!file && p===path,readFileSync:p=>{assert.equal(p,path);return file}};
    const environmentBonds={requireById:id=>id.endsWith('filesystem')?fs:id.endsWith('process')?{
      environment:()=>({ECHO_PDF_SYSTEM_FONT_PATHS:'exact:'+embedded.requested+'='+path})}:undefined};
    const doc=parse(bytes);
    const query=()=>read(doc,{scope:'text',fontDiagnostics:true},{environmentBonds});
    const run=query().items.find(r=>r.text==='中文');
    const evidence=run.fontDiagnostics;
    assert.equal(run.page,1);
    assert.ok(run.astSelection.nodeId);
    assert.equal(evidence.requested,embedded.requested);
    assert.ok(!JSON.stringify(query()).includes(path));
    const png=await raster(name,doc,1,2,environmentBonds);
    writeFileSync(join(out,kind+'.png'),png);
    cases[kind]={page:run.page,nodeId:run.astSelection.nodeId,text:run.text,rect:run.rect,sha:sha(png),evidence};
    assert.deepEqual(compile(doc),bytes);
  }
  const {exact,absent,sameName,damaged}=cases;
  assert.equal(new Set(Object.values(cases).map(c=>c.nodeId)).size,1);
  assert.equal(exact.evidence.sha256,embedded.sha256);
  assert.equal(exact.evidence.mapped,2);
  assert.ok(exact.evidence.glyphs.every(g=>Math.abs(g.delta)<.01));
  assert.equal(absent.evidence.match,'unresolved');
  assert.equal(absent.evidence.sha256,undefined);
  assert.equal(absent.evidence.unresolved,2);
  assert.equal(damaged.evidence.match,'unresolved');
  assert.equal(sameName.evidence.sha256,sha(variant));
  assert.equal(sameName.evidence.matched,exact.evidence.matched);
  assert.ok(Math.abs(sameName.evidence.glyphs[0].delta)>1);
  assert.ok(Math.abs(sameName.evidence.glyphs[1].delta)<.01);
  assert.deepEqual(sameName.rect,exact.rect);
  save('font-diagnostics',{name,digest:sha(bytes),embedded,cases});
});
