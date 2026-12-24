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
import { out, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { readFileSync, copyFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
const file='pdf-core-mokrew-k106-reading-order-20261214-1c86.pdf';
const title='ANNUAL SERVICE REPORT FOR ALL DIVISIONS';
const note='[1] Audited amounts';
const expected=[title,'Left 1','Left 2','Left 3','Right 1','Right 2','Right 3','Note 1','Note 2','Note 3','王明',note];
const text=rows=>rows.map(i=>i.text);
const physical=[title,'Left 1','Right 1','Note 1','Left 2','Right 2','Note 2','Left 3','Right 3','Note 3','王明',note];

test('PDF-K-105/106/109 Agent verifies column order, actual text, independent alternatives and conflicting MCID ownership',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const ask=async(page,order='reading')=>(await ctx.query(id,'text',{page,order})).items;
  const groups=async page=>(await ctx.query(id,'paragraphs',{page,regions:'all'})).items;
  const before=await ctx.send('document.status',{id});
  const one=await ask(1),paint=await ask(1,'drawing');
  assert.deepEqual(text(one),expected);
  assert.deepEqual(text(paint),physical);
  assert.deepEqual(one.map(i=>i.contentSource.operatorIndex),expected.map(s=>paint.find(item=>item.text===s).contentSource.operatorIndex));
  assert.deepEqual(one.slice(1,10).map(i=>i.readingColumn),[1,1,1,2,2,2,3,3,3]);
  assert.equal(one[7].readingRegion,'side-column');
  assert.equal(one[10].writingMode,1);
  assert.equal(one[10].readingRegion,'vertical');
  assert.equal((await groups(1)).at(-1).region.kind,'note');
  const two=await groups(2);
  assert.deepEqual(text(two).slice(0,5),['PAYMENT','DRAFT','Unit','32.00','7']);
  for(const [index,g] of two.slice(0,5).entries()){
    assert.equal(g.confidence,'low');
    assert.equal(g.assessment.reason,index<2?'overlap':'separated-cells');
    assert.equal(g.assessment.extractable,true);
    assert.equal(g.assessment.structure,'unverified');
    assert.equal(g.readOnly,true);
    assert.equal(g.editTarget,undefined);
    assert.deepEqual(g.assessment.candidates.map(c=>c.selection),g.parts.map(p=>p.selection));
    assert.deepEqual(g.assessment.allowed,['read','select-source','edit-exact-source']);
  }
  const three=await ask(3),geometry=await ask(3,'geometry'),drawing=await ask(3,'drawing');
  assert.deepEqual(text(three),['INVOICE','Net fee']);
  assert.deepEqual(text(geometry),['Net fee','INVOICE']);
  assert.deepEqual(text(drawing),['Net fee','STAMP','INVOICE']);
  assert.equal(three[1].alternateDescription,'Fee in CNY');
  assert.equal(three[1].nativeText,'INK');
  assert.equal(three[1].evidence.confidence,'authored');
  assert.equal(three[1].readOnly,true);
  assert.equal(three[1].editTarget,undefined);
  assert.equal(drawing[1].semanticTag.artifact,true);
  assert.equal((await ctx.query(id,'search',{page:3,query:'Net fee'})).items.length,1);
  for(const query of ['STAMP','Fee in CNY','INK'])assert.equal((await ctx.query(id,'search',{page:3,query})).items.length,0);
  const four=await groups(4),{issues,reason,source}=four[0].readingOrder;
  assert.deepEqual(text(four),['TOP','TWIN','BOTTOM','ORPHAN']);
  assert.equal(source,'geometry');
  assert.equal(reason,'conflicting-tags');
  assert.deepEqual(issues.map(i=>[i.code,i.mcid]),[
    ['duplicate-mcid',0],['multiple-owners',0],['parent-mismatch',1],['missing-owner',3],['missing-parent',3],['unpainted-mcid',2]]);
  assert.equal(issues[0].owners.length,2);
  assert.equal(issues[0].operators.length,2);
  assert.ok(four.every(g=>g.readOnly && !g.editTarget && g.assessment.candidates.length===1 && g.confidence==='low'));
  await assert.rejects(ctx.tool('document_edit',{id,revision:before.revision,edit:{operation:'replaceText',pageNumber:4,
    target:{nodeId:four[0].id},text:'OVERWRITE'}}));
  assert.deepEqual(await ctx.send('document.status',{id}),before);
  assert.deepEqual(readFileSync(path),sample(file));
  save('order',{file,projection:one.map(i=>[i.text,i.readingColumn,i.readingRegion,i.contentSource]),physical,
    two:two.map(p=>[p.text,p.assessment]),three,geometry:text(geometry),drawing:text(drawing),four:four.map(p=>[p.text,p.assessment]),issues});
}));

test('PDF-K-104 author breaks distinguish wrapped whitespace, forced lines and blank paragraphs across saves',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const groups=async doc=>(await ctx.query(doc,'paragraphs',{page:2})).items;
  const first=await groups(id),before=await ctx.send('document.status',{id});
  const seed='Alpha beta\nGamma\n\nDelta';
  const target=first.find(g=>g.text==='Alpha').parts[0].editTarget;
  const edit={operation:'setTextBlockGeometry',pageNumber:2,target,text:seed,width:51,height:160,dy:-90};
  await ctx.tool('document_edit',{id,revision:before.revision,edit});
  const inspect=async(doc,want)=>{
    const result=await groups(doc);
    const p=result.find(p=>p.text===want);
    assert.ok(p,JSON.stringify(text(result)));
    assert.deepEqual(p.boundaries.map(b=>[b.kind,b.offset,b.length,b.source]),[
      ['wrap',6,0,'layout'],['forced',10,1,'layout'],['paragraph-gap',16,2,'layout']]);
    assert.equal(p.parts[0].text,'Alpha ');
    for(const part of p.parts)assert.equal(want.slice(part.groupStart,part.groupEnd),part.text);
    assert.deepEqual(result.filter(r=>r!==p).map(r=>[r.text,r.parts[0].bounds]),first.filter(r=>r.text!=='Alpha').map(r=>[r.text,r.parts[0].bounds]));
    return p;
  };
  const initial=await inspect(id,seed);
  const change={operation:'replaceText',pageNumber:2,target:initial.parts[2].editTarget,replacements:[{start:1,end:2,text:'e'}]};
  const expected=seed.replace('Gamma','Gemma');
  await ctx.tool('document_edit',{id,revision:(await ctx.send('document.status',{id})).revision,edit:change});
  const edited=await inspect(id,expected);
  for(const direction of ['undo','undo','redo','redo']) {
    const r=await ctx.send('document.command',{id,direction});
    const cursor=(await ctx.send('document.status',{id})).cursor;
    if(cursor===0)assert.deepEqual(text(await groups(id)),text(first));
    else await inspect(id,cursor===1?seed:expected);
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const doc=await ctx.send('document.open',{path,editor:true});
  const reopened=await inspect(doc.id,expected);
  const ext=execFileSync(verifier,['-c','import pymupdf as m,sys;print(m.open(sys.argv[1])[1].get_text())',path],{encoding:'utf8'});
  assert.match(ext,/Alpha\s+beta\s+Gemma\s+Delta/);
  assert.doesNotMatch(ext,/Gamma/);
  copyFileSync(path,join(out,'paragraph.pdf'));
  save('breaks',{file,expected,initial,edited,reopened,ext,sha:sha(readFileSync(path))});
}));
