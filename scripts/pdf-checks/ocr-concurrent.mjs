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
import test from 'node:test';
import assert from 'node:assert/strict';
import {copyFileSync, existsSync, readFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {verifier, out, sample, save, setup, sha} from './support/runtime.mjs';

const languages=['en-US'];
const inspect=(before,after)=>JSON.parse(execFileSync(verifier,['-c',`
import sys,json,hashlib,pymupdf,pikepdf
def pixels(page): return hashlib.sha256(page.get_pixmap(matrix=pymupdf.Matrix(1.5,1.5)).samples).hexdigest()
with pikepdf.open(sys.argv[2],attempt_recovery=False) as pdf,pymupdf.open(sys.argv[1]) as a,pymupdf.open(sys.argv[2]) as b:
 assert not pdf.check_pdf_syntax()
 assert len(a)==len(b)
 rows=[]
 for p,q in zip(a,b):
  assert pixels(p)==pixels(q)
  rows.append(dict(pixels=pixels(p),text=q.get_text()))
 print(json.dumps(rows))`,before,after],{encoding:'utf8'}));
test('PDF-K-LOCAL-019 concurrent local OCR keeps page and document identities through separate output and reopen',()=>setup(async ctx=>{
  const files=['pdf-05-image-only-ocr.pdf','pdf-ui-mixed-native-ocr-line-20261211.pdf'];
  const docs=[];
  for(const name of files)docs.push({name,...await ctx.open(name)});
  const status=({id})=>ctx.send('document.status',{id});
  const initial=await Promise.all(docs.map(status));
  const verifySource=async()=>{
    assert.deepEqual(await Promise.all(docs.map(status)),initial);
    for(const {name,path}of docs)assert.equal(sha(readFileSync(path)),sha(sample(name)));
  };
  const timeline=[];
  const recognize=async({id},page)=>{
    timeline.push({id,page,start:performance.now()});
    const {content}=await ctx.send('document.preview',{id,view:'ocr',page,languages,reviewDigits:true});
    timeline.push({id,page,finished:performance.now()});
    assert.equal(content.pageNumber,page);
    const ast=await ctx.query(id,'ocr-candidates',{page});
    assert.equal(ast.stage,'unconfirmed');
    assert.equal(ast.compiled,false);
    assert.equal(ast.candidateId,content.candidateId);
    assert.deepEqual(ast.items.map(line=>line.text),content.runs.map(line=>line.text));
    const decisions=ast.items.filter(line=>line.sensitive).map(({lineId,text})=>({lineId,text,confirmed:true}));
    return {proposal:{pageNumber:page,candidateId:ast.candidateId,decisions},
      items:ast.items.map(({lineId,text,rect})=>({lineId,text,rect})),pageId:ast.pageId,digest:ast.details.inputSha256};
  };
  const [first,second,mixed]=await Promise.all([recognize(docs[0],1),recognize(docs[0],2),recognize(docs[1],1)]);
  assert.ok(timeline.slice(0,3).every(item=>item.start!==undefined));
  assert.equal(new Set([first,second,mixed].map(item=>item.proposal.candidateId)).size,3);
  assert.equal(new Set([first,second,mixed].map(item=>item.digest)).size,3);
  assert.ok(first.items.some(line=>line.text.includes('OCR-NB-118')));
  assert.ok(second.items.some(line=>line.text.includes('OCR-NB-119')));
  assert.deepEqual(mixed.items.map(item=>item.text),['SCANNED BRAVO','NATIVE ALPHA']);
  await verifySource();
  const saveCopy=(doc,revision,items,file)=>ctx.send('document.save',{
    id:doc.id,revision,copy:'pdf-ocr-copy',format:'pdf',path:join(ctx.project,file),languages,
    pages:items.map(item=>item.proposal.pageNumber),proposals:items.map(item=>item.proposal),
  });
  const fail='foreign.pdf',rejections=[];
  for(const [docIndex,proposal] of [[0,mixed],[1,first],[0,{proposal:{...second.proposal,pageNumber:1}}]]){
    await assert.rejects(saveCopy(docs[docIndex],initial[docIndex].revision,[proposal],fail),error=>{
      rejections.push(error.message);return /失效/u.test(error.message);
    });
    assert.ok(!existsSync(join(ctx.project,fail)));
  }
  await verifySource();
  const outputs=await Promise.all([saveCopy(docs[0],initial[0].revision,[first,second],'scan.pdf'),
    saveCopy(docs[1],initial[1].revision,[mixed],'mixed.pdf')]);
  await verifySource();
  const evidence=[];
  for(const [i,doc]of docs.entries()){
    const destination=outputs[i].path;
    const original=doc.path;
    const check=async(path,expected,name)=>{
      const fresh=await ctx.send('document.open',{path,editor:true});
      const texts=[];
      for(let page=1;page<=expected.length;page++){
        const rows=(await ctx.query(fresh.id,'text',{page,order:'drawing',limit:100})).items;
        const hidden=rows.filter(t=>t.sourceType==='ocr-hidden').map(t=>t.text);
        assert.deepEqual(hidden,expected[page-1]);
        const native=rows.filter(t=>t.sourceType==='native').map(t=>t.text);
        assert.deepEqual(native,i===0?[]:['NATIVE ALPHA','NATIVE END']);
        assert.equal((await ctx.query(fresh.id,'ocr-candidates',{page})).stage,'none');
        texts.push({hidden,native});
      }
      const external=inspect(original,path);
      if(!i){for(const [page,text]of ['OCR-NB-118','OCR-NB-119'].entries())assert.equal(external[page].text.split(text).length,2)}
      else assert.equal(external[0].text.split('SCANNED BRAVO').length,2);
      copyFileSync(path,join(out,name));
      evidence.push({name,digest:sha(readFileSync(path)),texts,external});
      return fresh;
    };
    const wanted=i===0?[first,second,{items:[]}]:[mixed];
    const expected=wanted.map(row=>row.items.map(line=>line.text));
    const current=await check(destination,expected,i?'mixed.pdf':'scan.pdf');
    const next=await recognize(current,1);
    if(next.items.length){
      const output=await saveCopy(current,current.revision,[next],i?'again-mixed.pdf':'again-scan.pdf');
      await check(output.path,expected,i?'again-mixed.pdf':'again-scan.pdf');
    }
  }
  await verifySource();
  save('concurrent-ocr',{sources:docs.map(doc=>({name:doc.name,sha:sha(sample(doc.name))})),
    timeline,first,second,mixed,rejections,evidence});
}));
