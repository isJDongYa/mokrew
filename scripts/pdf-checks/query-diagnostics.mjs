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
import test from 'node:test';
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { setup, sample, sha, save, parse, engine, out } from './support/runtime.mjs';

const atlas='pdf-39-native-graphics-operator-atlas.pdf';
const faults='pdf-core-mokrew-k053-boundaries-20261214-f47c.pdf';
const mixed='pdf-37-hybrid-reference-and-filter-pipeline.pdf';
const {readPdfAstContentStream}=await engine('document/pdfDocumentAst');
const reference=(objectNumber,generationNumber=0)=>({kind:'ref',objectNumber,generationNumber});

test('PDF-KQ-005 bind each cursor to one stream and distinguish encoded, decoded and inline-image failure ranges',()=>setup(async({query,open,send})=>{
  const {id,path}=await open(atlas);
  const state=await send('document.status',{id});
  const args={page:1,objectNumber:4,generationNumber:0,limit:63};
  const all=[],windows=[];
  let cursor;
  do {
    const section=await query(id,'content-stream',{...args,...(cursor?{cursor}:{})});
    assert.equal(section.offset,all.length);
    assert.equal(section.opaque,false);
    assert.equal(section.uninterpreted,undefined);
    assert.equal(section.total,561);
    assert.equal(section.complete,!section.nextCursor);
    assert.deepEqual(section.nodes.map(n=>n.index),Array.from(section.nodes,(_,index)=>all.length+index));
    all.push(...section.nodes.map(n=>[n.nodeId,n.operator,n.sourceSpan]));
    windows.push({offset:section.offset,count:section.nodes.length,total:section.total,complete:section.complete});
    cursor=section.nextCursor;
    if (windows.length===1) {
      assert.ok(cursor);
      await assert.rejects(query(id,'content-stream',{...args,cursor,objectNumber:5}),/游标/u);
      await assert.rejects(query(id,'content-stream',{...args,cursor,limit:18}),/游标/u);
    }
    assert.ok(windows.length<=9);
  } while(cursor);
  assert.equal(all.length,561);
  assert.equal(new Set(all.map(([key])=>key)).size,all.length);
  const ast=parse(sample(atlas),{repairPageTree:false});
  const raw=readPdfAstContentStream(ast,reference(4));
  assert.deepEqual(all,raw.nodes.map(n=>[n.nodeId,n.operator,n.sourceSpan]));
  assert.deepEqual(readFileSync(path),sample(atlas));
  assert.deepEqual(await send('document.status',{id}),state);
  const other=await open(faults),issues=[];
  for (const [objectNumber,space,start,end,errorAt] of [[6,'decoded',0,37,12],[8,'decoded',45,79,45],[13,'encoded',0,6]]) {
    const section=await query(other.id,'content-stream',{objectNumber});
    const range=section.uninterpreted;
    assert.ok(section.opaque && !section.complete && !section.nextCursor);
    assert.deepEqual([range.space,range.start,range.end,range.errorAt],[space,start,end,errorAt]);
    assert.equal(range.code,section.diagnostics[0].code);
    assert.ok(section.nodes.every(n=>!n.editTarget && !n.editTargets));
    issues.push({objectNumber,range,diagnostics:section.diagnostics});
  }
  assert.deepEqual(readFileSync(other.path),sample(faults));
  save('query-stream',{atlas,digest:sha(sample(atlas)),windows,all,faults,faultDigest:sha(sample(faults)),issues});
}));

test('PDF-KQ-021 isolate an unresolved reference to the affected page without echoing content or arbitrary keys',()=>setup(async({query,project,send})=>{
  const baseline=sample(mixed),path=join(project,'damaged.pdf');
  const altered=Buffer.from(baseline.toString('latin1')
    .replace('/F1 21 0 R','/ZZ 97 1 R')
    .replace('Harbor xref inspection','UNPUBLISHED TITLE DATA'),'latin1');
  assert.equal(altered.length,baseline.length);
  assert.notDeepEqual(altered,baseline);
  writeFileSync(path,altered);
  const {id}=await send('document.open',{path,editor:true});
  const initial=await send('document.status',{id});
  const first=await query(id,'diagnostics',{limit:1});
  const next=await query(id,'diagnostics',{limit:1,cursor:first.nextCursor});
  assert.ok(first.nextCursor && !next.nextCursor);
  assert.equal(first.items.length,1);
  assert.equal(next.items.length,1);
  const [retired]=first.items,[issue]=next.items;
  assert.equal(retired.impact.scope,'document');
  assert.equal(issue.code,'pdf-reference.unresolved');
  assert.deepEqual(issue.ownerRef,reference(3));
  assert.deepEqual(issue.ref,reference(97,1));
  assert.deepEqual(issue.impact,{scope:'pages',pages:[1],pageCount:1});
  assert.deepEqual(issue.path,['Resources','Font','[name]']);
  assert.equal(issue.source.objectSpan.startOffset,altered.indexOf('3 0 obj'));
  const overview=await query(id,'overview');
  assert.deepEqual(overview.diagnostics,[retired,issue]);
  for (const record of [first,next,overview.diagnostics]) {
    assert.doesNotMatch(JSON.stringify(record),/UNPUBLISHED|Harbor|RetiredWitness|"ZZ"/u);
  }
  assert.deepEqual(await send('document.status',{id}),initial);
  assert.deepEqual(readFileSync(path),altered);
  assert.deepEqual(sample(mixed),baseline);
  writeFileSync(join(out,'query-broken-reference.pdf'),altered);
  save('query-diagnostic',{mixed,original:sha(baseline),digest:sha(altered),retired,issue});
}));
