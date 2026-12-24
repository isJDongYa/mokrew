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
import { treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { parse, compile, sha, out, sample, save, engine } from './support/runtime.mjs';

const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
const inspect=(bytes,ast)=>{
  const model=ast.model;
  assert.deepEqual(model.objectReferences.unresolved,[]);
  assert.equal(model.xref.repairs?.length??0,0);
  const entries=[];
  for(const [key,entry] of model.xref.entries){
    if(entry.kind==='free')continue;
    const {objectNumber:n,generationNumber:g,kind,source}=entry;
    assert.equal(key,n+' '+g);
    assert.ok(model.objects.has(key));
    assert.ok(ast.objectNodes.has(key));
    if(kind==='in-use'){
      const words=bytes.subarray(entry.offset,entry.offset+60).toString('latin1').split(/\s+/u,3);
      assert.deepEqual(words,[String(n),String(g),'obj']);
      entries.push({key,kind,offset:entry.offset,source:source.sectionKind});
    }else{
      assert.equal(kind,'compressed');
      assert.equal(g,0);
      assert.equal(model.xref.entries.get(entry.objectStreamNumber+' 0').kind,'in-use');
      entries.push({key,kind,container:entry.objectStreamNumber,index:entry.objectStreamIndex,source:source.sectionKind});
    }
  }
  assert.equal(entries.length,model.objects.size);
  return {digest:sha(bytes),revisions:model.xref.revisions.length,pages:model.getPages().length,entries,
    sections:model.xref.sections.map(s=>s.kind)};
};
const results=[];
for(const [id,name] of [
  ['classic','arch07-R417-6664a25f.pdf'],
  ['compact','pdf-core-mokrew-k195-198-duplicated-private-20261214-8e32.pdf'],
  ['color','arlington-reference-wave2/openprinting-cie-color-gamut.pdf'],
]){
  const input=sample(name),ast=parse(input),source=inspect(input,ast);
  const strategy=plan(ast,'full','copy');
  assert.ok(strategy.canCompile&&!strategy.preservePrefix&&strategy.requiresXref);
  const path=join(out,id+'.pdf');
  writeFileSync(path,compile(ast,{mode:'full'}));
  const bytes=readFileSync(path);
  assert.notDeepEqual(bytes,input);
  const written=inspect(bytes,parse(bytes));
  assert.equal(written.revisions,1);
  assert.equal(written.pages,source.pages);
  assert.deepEqual(written.sections,['table']);
  assert.deepEqual(input,sample(name));
  results.push({id,name,source,written});
  console.log(id,source.entries.length,source.entries.filter(e=>e.kind==='compressed').length,written.entries.length);
}
const malformed='pdf-37-hybrid-reference-and-filter-pipeline.pdf';
const bad=parse(sample(malformed)),blocked=plan(bad,'full','copy');
assert.ok(!blocked.canCompile&&blocked.blockers.some(b=>b.code==='unresolved-reference'));
assert.throws(()=>compile(bad,{mode:'full'}),/22 0/);
save('locations',{build:sha(readFileSync(treeLock)),results,malformed,blockers:blocked.blockers});
