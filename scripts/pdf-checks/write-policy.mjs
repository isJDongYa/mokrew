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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { out, sample, sha, save, engine, read, parse, compile } from './support/runtime.mjs';
const {planPdfCompilation}=await engine('document/pdfDocumentCompiler');
const fixture='arch07-R417-6664a25f.pdf';
const revisions=bytes=>read(parse(bytes),{scope:'overview'}).syntax.revisionCount;
const content=bytes=>read(parse(bytes),{scope:'text'}).items.map(run=>run.text);

test('preservation and full rewrite are distinct physical outputs for the same PDF AST',()=>{
  const source=sample(fixture),ast=parse(source);
  const plan=planPdfCompilation(ast);
  assert.equal(plan.strategy,'original');
  assert.equal(plan.digest,sha(source));
  assert.equal(plan.requiresXref,false);
  const stable=join(out,'original.pdf');
  writeFileSync(stable,compile(ast));
  const bytes=readFileSync(stable);
  assert.deepEqual(bytes,source);
  assert.equal(revisions(bytes),revisions(source));
  const full=join(out,'full.pdf');
  const rewrite=planPdfCompilation(ast,'full','copy');
  assert.equal(rewrite.canCompile,true);
  assert.equal(rewrite.preservePrefix,false);
  writeFileSync(full,compile(ast,{mode:'full'}));
  const rewritten=readFileSync(full);
  assert.equal(revisions(rewritten),1);
  assert.deepEqual(content(rewritten),content(source));
  assert.equal(sha(sample(fixture)),sha(source));
  save('reuse',{fixture,plan,sha:sha(bytes),count:revisions(bytes),rewrite,copySha:sha(rewritten),
    copyCount:revisions(rewritten),text:content(rewritten)});
});

test('a removal filter cannot publish a prefix, even with implicit incremental mode',()=>{
  const source=sample(fixture),ast=parse(source);
  const plan=planPdfCompilation(ast,'incremental','remove-content');
  assert.equal(plan.canCompile,false);
  assert.equal(plan.blockers[0].code,'prefix-retained');
  const filter=()=>assert.fail('unexpected filter invocation before preflight');
  for (const mode of [undefined,'incremental']) {
    const path=join(out,'rejected-'+(mode??'implicit')+'.pdf');
    assert.throws(()=>writeFileSync(path,compile(ast,{mode,filter})),{code:'prefix-retained'});
    assert.equal(existsSync(path),false);
  }
  assert.equal(sha(sample(fixture)),sha(source));
  save('removal',{plan,hash:sha(source),emitted:[]});
});

test('a signed original remains intact when a full rewrite is rejected',()=>{
  const name='comparison-30-certified-and-approved.pdf';
  const signed=sample(name);
  const path=join(out,'signed.pdf');
  writeFileSync(path,signed);
  const ast=parse(readFileSync(path));
  const plan=planPdfCompilation(ast,'full');
  assert.equal(plan.canCompile,false);
  assert.equal(plan.signing,true);
  assert.ok(plan.blockers.some(item=>item.code==='signature'));
  assert.throws(()=>writeFileSync(path,compile(ast,{mode:'full'})),{code:'signature'});
  assert.deepEqual(readFileSync(path),signed);
  save('signed',{name,plan,original:sha(signed),after:sha(readFileSync(path)),revisions:revisions(signed)});
});
