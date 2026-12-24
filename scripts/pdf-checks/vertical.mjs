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
import { engine, fixtures, out, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { join, basename } from 'node:path';
import { execFileSync } from 'node:child_process';
import { copyFileSync, readFileSync } from 'node:fs';
const file='pdf-core-mokrew-k097-vertical-punctuation-20261214-30f6.pdf';
const jp='arlington-reference-cid/pdf-association-vertical-cid-text.pdf';
const selector={page:1,order:'drawing',glyphDetails:true,limit:100};
const command=(run,text)=>({operation:'replaceText',pageNumber:1,target:run.editTarget,text});
const revised='山、日月。';
const summary=items=>items.map(i=>[i.text,i.transform,i.glyphs.map(g=>[g.baseline,g.endPoint]),i.sourceCodes.map(c=>c.hex)]);

test('PDF-K-097 column shortening keeps suffix origin, overflow and ambiguous codes leave the AST untouched',async()=>{
  const {createPdf2DocumentSession:create}=await engine('editing/pdfDocumentSession');
  const session=create(file,sample(file));
  const rows=()=>read(session.ast(),{scope:'text',...selector}).items;
  const orig=session.ast(),prior=rows();
  const change=(text,flow)=>({operation:'replaceText',target:prior[1].editTarget,pageNumber:1,flow,replacements:[{start:0,end:2,text}]});
  assert.throws(()=>session.apply(change('日、月','preserve-position')),/原位替换/);
  assert.throws(()=>session.apply(change('日'.repeat(14),'inline')),/页面边界|相邻文字/);
  assert.throws(()=>session.apply(change('A','inline')),/U\+0041|无法编码/);
  assert.equal(session.ast(),orig);
  session.apply(change('月','preserve-position'));
  const after=rows();
  assert.equal(after[1].text,'月');
  assert.equal(after[2].text,'。');
  assert.deepEqual(after[2].glyphs[0].baseline,prior[1].glyphs[2].baseline);
  assert.deepEqual(summary(after.slice(3)),summary(prior.slice(2)));
});
for (const source of [jp,file])test('PDF-K-097 AST edit and reopen '+basename(source),()=>setup(async ({project,send,query,tool})=>{
  const path=join(project,basename(source));
  copyFileSync(join(fixtures,source),path);
  const {id}=await send('document.open',{path,editor:true});
  await send('document.mode',{id,edit:true});
  const ask=async id=>(await query(id,'text',selector)).items;
  const before=await ask(id);
  const index=before.indexOf(before.filter(i=>i.writingMode===1)[1]);
  const target=before[index];
  const expected=source===jp?'「縦書き、テスト。」':revised;
  const codes=new Map(before.filter(i=>i.writingMode===1).flatMap(i=>i.sourceCodes.map(g=>[g.unicode,g.hex])));
  const edits=[command(target,expected)];
  if(source===file)edits.push(command(before[4],'SLOPED'));
  const {revision}=await send('document.status',{id});
  await tool('document_edit',{id,revision,edit:{operation:'batch',edits}});
  const after=await ask(id);
  assert.equal(after.length,before.length);
  const item=after[index];
  assert.equal(item.text,expected);
  assert.deepEqual(item.sourceCodes.map(c=>c.hex),Array.from(expected,c=>codes.get(c)));
  assert.deepEqual(item.transform,target.transform);
  assert.equal(item.writingMode,1);
  for(const [i,g] of item.glyphs.entries()){
    if(i<target.glyphs.length)assert.deepEqual(g.baseline,target.glyphs[i].baseline);
    if(i>0)assert.deepEqual(g.baseline,item.glyphs[i-1].endPoint);
    assert.equal(g.endPoint[0],g.baseline[0]);
    assert.ok(g.endPoint[1]<g.baseline[1]);
  }
  for(const [i,r] of before.entries())if(i!==index && r.text!=='SLOPE')assert.deepEqual(summary([after[i]]),summary([r]));
  if(source===file){
    assert.deepEqual(after[4].transform,before[4].transform);
    assert.equal(after[4].text,'SLOPED');
    assert.deepEqual(after[4].glyphs[5].baseline,before[4].glyphs[4].endPoint);
    assert.ok(Math.abs(after[4].glyphs[0].endPoint[1]-54-19*.667*.342)<.01);
  }
  for(const direction of ['undo','redo']){
    await send('document.command',{id,direction});
    assert.deepEqual(summary(await ask(id)),summary(direction==='undo'?before:after));
  }
  await send('document.save',{id});
  await send('document.discard',{id});
  const reopened=await send('document.open',{path,editor:true});
  assert.deepEqual(summary(await ask(reopened.id)),summary(after));
  const raw=item.sourceCodes.map(c=>c.hex).join('');
  const checks=JSON.parse(execFileSync(verifier,['-c',`import sys,json,pikepdf as p
pdf=p.open(sys.argv[1])
runs=[]
for op in p.parse_content_stream(pdf.pages[0]):
 if str(op.operator) in ('TJ','Tj'):
  runs.extend(bytes(v).hex() for v in (op.operands[0] if str(op.operator)=='TJ' else op.operands) if isinstance(v,p.String))
assert sys.argv[2].lower() in runs
print(json.dumps(dict(hex=sys.argv[2],count=len(runs))))`,path,raw],{encoding:'utf8'}));
  copyFileSync(path,join(out,basename(path)));
  save(source===jp?'japanese':'columns',{source,index,expected,checks,edited:summary(after)[index],sha256:sha(readFileSync(path))});
}));
