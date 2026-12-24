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
import { environmentBonds } from './support/raster.mjs';
import { engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
const {planPdfTextStyle:plan}=await engine('editing/pdfTextStyleEditing');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const short='pdf-core-mokrew-k092-cjk-cid-20261214-a7d6.pdf';
const large='pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf';
const phrase='合计（上海），发货。';
const text=phrase.repeat(3)+'\n'+phrase.repeat(2);
const options={text,width:147,height:365,lineHeight:22,indent:0,align:'justify',
  paragraphs:[{indent:25,after:7},{hanging:19,before:2,lineHeight:24}]};
const edit=(row,pageNumber,layout)=>({operation:'reflowTextBlock',target:row.editTarget,
  pageNumber,start:0,end:row.text.length,layout});
const py=verifier;
function verify(path) {
  const rows=JSON.parse(execFileSync(py,['-c',`
import pymupdf as m,sys,json,pikepdf
with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
with m.open(sys.argv[1]) as d:
 page=d[0]
 result={}
 for block in page.get_text('rawdict')['blocks']:
  for l in block.get('lines',[]):
   for span in l['spans']:
    for c in span['chars']:
     x,y=c['origin']
     result.setdefault(round(page.rect.height-y),[]).append([round(x,3),c['c']])
 print(json.dumps([[y,r[0][0],''.join(c[1] for c in r)] for y,r in result.items()]))
`,path],{encoding:'utf8'}));
  assert.deepEqual(rows.slice(0,7).map(r=>r.slice(0,2)),[[458,55],[436,30],[414,30],[392,30],[361,30],[337,49],[313,49]]);
  assert.equal(rows.slice(0,7).map(v=>v[2]).join('').replaceAll(' ',''),text.replace('\n',''));
  assert.equal(rows.at(-1)[2],'AB-1209');
  return rows;
}

test('PDF-K-096/124 two explicit Chinese paragraphs with opposite indents, reversible source mappings and independent physical reopen',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(short);
  const lines=async (handle=id)=>(await ctx.query(handle,'text',{page:1})).items;
  const before=await lines();
  const first=before[0];
  const revision=(await ctx.send('document.status',{id})).revision;
  const apply=layout=>ctx.tool('document_edit',{id,revision,edit:edit(first,1,layout)});
  const p=async (handle=id)=>(await ctx.query(handle,'paragraphs',{page:1})).items;
  assert.equal((await p())[0].paragraphs[0].source,'inferred');
  for(const bad of [{height:100},{paragraphs:[{}]},{paragraphs:[{hanging:147},{}]}]) {
    await assert.rejects(apply({...options,...bad}),/超出|段落/);
    assert.deepEqual(await lines(),before);
  }
  await apply(options);
  const changed=await lines();
  const geometry=rows=>rows.map(r=>[r.text,r.x,r.y,r.width].map(x=>typeof x==='number'?Math.round(x*100)/100:x));
  assert.deepEqual(geometry(changed).at(-1),geometry(before).at(-1));
  const block=(await p())[0];
  assert.equal(block.text,text);
  assert.deepEqual(block.paragraphs.map(i=>[i.source,i.indent,i.hanging,i.before,i.after,i.lineHeight,i.align]),
    [['explicit',25,0,0,7,22,'justify'],['explicit',0,19,2,0,24,'justify']]);
  for(const part of block.parts){
    assert.equal(block.text.slice(part.groupStart,part.groupEnd),part.text);
    assert.ok(part.selection.nodeId);
  }
  assert.equal(block.parts[0].selection.nodeId,first.astSelection.nodeId);
  const byNode=(await ctx.query(id,'paragraphs',{page:1,nodeId:block.parts.at(-1).selection.nodeId})).items;
  assert.equal(byNode[0].text,text);
  for(const [y,length] of [[392,128],[313,96]]){
    const row=changed.filter(r=>r.y===y);
    assert.equal(row.length,1);
    assert.equal(row[0].width,length);
  }
  for(const direction of ['undo','redo']){
    await ctx.send('document.command',{id,direction});
    assert.deepEqual(geometry(await lines()),geometry(direction==='undo'?before:changed));
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const next=await ctx.send('document.open',{path,editor:true});
  assert.deepEqual(geometry(await lines(next.id)),geometry(changed));
  const group=(await p(next.id))[0];
  assert.equal(group.text,text);
  assert.deepEqual(group.paragraphs,block.paragraphs);
  copyFileSync(path,join(out,'reopened.pdf'));
  save('reflow',{name:short,hash:sha(readFileSync(path)),actual:verify(path),block,group});
}));

test('PDF-K-100 1000-page AST reflows only the affected line, compare a fresh model, three anchor pages and actual saved text',()=>{
  const bytes=sample(large);
  const session=open(large,bytes);
  const page=731;
  const lines=(ast,n=page)=>read(ast,{scope:'text',page:n,order:'drawing'}).items.map(r=>[r.text,r.x,r.y,r.width]);
  const row=read(session.ast(),{scope:'text',page}).items[0];
  const guards=ast=>[1,730,732,1000].map(n=>lines(ast,n));
  const baseline=guards(session.ast());
  const content=Array.from({length:19},(_,i)=>'Parcel '+String(1000+i)+' ').join('');
  const layout={text:content,width:295,height:224,indent:0,lineHeight:22,align:'left'};
  const cmd=layout=>({...edit(row,page,layout),kind:'pdf.reflowTextBlock'});
  const measure=(model,options)=>plan(model,cmd(options),environmentBonds,'layout').layout;
  const original=measure(session.model,layout);
  assert.equal(original.work.processed,10);
  const changed={...layout,text:content.slice(0,80)+'7'+content.slice(81)};
  const result=measure(session.model,changed);
  assert.deepEqual(result.work,{strategy:'incremental',firstChanged:4,processed:1,stop:4,reused:9,stableAfter:4});
  const fresh=measure(parse(bytes).model,changed);
  assert.equal(fresh.work.strategy,'full');
  assert.deepEqual(result.lines,fresh.lines);
  assert.equal(fresh.overflow,false);
  const scenarios=[];
  for(const patch of [{text:content.slice(0,80)+' extra '+content.slice(81)},{text:content.slice(0,100)+content.slice(110)},
      {width:294},{lineHeight:21},{indent:23},{hanging:19},{align:'center'},{align:'right'},{}]) {
    const next={...changed,...patch};
    const local=measure(session.model,next);
    const full=measure(parse(bytes).model,next);
    assert.equal(full.work.strategy,'full');
    assert.deepEqual(local.lines,full.lines);
    assert.equal(local.overflow,full.overflow);
    if(!patch.text)assert.equal(local.work.strategy,'full');
    scenarios.push({patch,work:local.work});
  }
  assert.deepEqual(guards(session.ast()),baseline);
  const before=lines(session.ast());
  session.apply(edit(row,page,changed));
  const after=lines(session.ast());
  assert.equal(after.map(r=>r[0]).join(''),changed.text);
  assert.deepEqual(guards(session.ast()),baseline);
  session.undo();
  assert.deepEqual(lines(session.ast()),before);
  session.redo();
  assert.deepEqual(lines(session.ast()),after);
  const saved=session.serialize();
  const again=parse(saved);
  assert.deepEqual(lines(again),after);
  assert.deepEqual(guards(again),baseline);
  const path=join(out,'long.pdf');
  execFileSync(py,['-c',`
import sys,pikepdf as p,pymupdf as m
from pathlib import Path
path=Path(sys.argv[1])
path.write_bytes(sys.stdin.buffer.read())
with p.open(path,attempt_recovery=False) as d: assert len(d.pages)==1000 and not d.check_pdf_syntax()
with m.open(path) as d:
 assert d[730].get_text().replace(' ','').replace(chr(10),'')==sys.argv[2].replace(' ','')
 assert 'Parcel 0730' in d[729].get_text() and 'Parcel 0732' in d[731].get_text()
`,path,changed.text],{input:saved});
  save('local',{name:large,original:sha(bytes),saved:sha(saved),baseline,result,fresh,scenarios,before,after});
  session.close();
});
