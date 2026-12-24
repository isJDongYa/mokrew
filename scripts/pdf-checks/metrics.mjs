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
import { out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { execFileSync } from 'node:child_process';
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
const file='pdf-core-mokrew-k086-font-boundaries-20261214-cd72.pdf';
const cid='pdf-60-native-cid-vertical-and-cff-fonts.pdf';
const selector={page:4,order:'drawing',glyphDetails:true};
const query=ast=>read(ast,{scope:'text',...selector}).items;
const distance=(a,b)=>Math.max(...a.map((n,i)=>Math.abs(n-b[i])));
const positions=items=>items.flatMap(r=>r.glyphs.map(g=>g.origin));
function external(path){
  const result=execFileSync(verifier,['-c',`import pymupdf,sys,json
d=pymupdf.open(sys.argv[1])
p=d[3]
print(json.dumps([[c[2][0],p.rect.height-c[2][1]] for span in p.get_texttrace() for c in span["chars"]]))`,path],{encoding:'utf8'});
  return JSON.parse(result);
}
function measure(items,ref){
  const anchors=positions(items);
  assert.equal(anchors.length,ref.length);
  const worst=Math.max(...anchors.map((p,i)=>distance(p,ref[i])));
  assert.ok(worst<.01,'MuPDF position drift '+worst);
  assert.equal(items[0].text.length,219);
  let x=25,error=0;
  for(const [i,glyph] of items[0].glyphs.entries()){
    error=Math.max(error,distance(glyph.origin,[x,362]));
    x+=.92*(.6*7+.15+(items[0].text[i]===' '?.55:0));
    error=Math.max(error,distance(glyph.endPoint,[x,362]));
  }
  assert.ok(error<1e-6);
  const mirror=items.find(x=>x.text.startsWith('MIRROR'));
  assert.ok(mirror.rect[0]<500 && mirror.rect[2]===590);
  assert.ok(mirror.glyphs.every(g=>g.endPoint[0]<g.baseline[0] && g.nativeAdvance<0));
  const rotated=items.find(x=>x.text==='ROTATE');
  assert.equal(rotated.writingMode,undefined);
  assert.ok(rotated.glyphs.every(g=>g.baseline[0]===730 && g.endPoint[1]>g.baseline[1]));
  return {error,worst,samples:items.map(i=>[i.text.slice(0,11),i.rect,
    [0,Math.floor(i.glyphs.length/2),i.glyphs.length-1].map(n=>i.glyphs[n])])};
}

test('PDF-K-066/084 vertical W2 origins, hit boxes and rotated horizontal advances are distinct',()=>{
  const ast=parse(sample(cid));
  const [vertical]=read(ast,{scope:'text',page:1,glyphDetails:true}).items.filter(r=>r.writingMode===1);
  assert.deepEqual(vertical.glyphs.map(g=>g.baseline),[[276,268],[276,221]]);
  assert.deepEqual(vertical.glyphs.map(g=>g.endPoint),[[276,221],[276,164]]);
  assert.deepEqual(vertical.rect,[259,173,296.5,272]);
  for(const [index,g] of vertical.glyphs.entries()){
    assert.equal(g.origin[0],vertical.verticalGlyphs[index].points[0]);
    const rect=[g.origin[0],g.origin[1],g.origin[0]+1,g.origin[1]+1];
    assert.ok(read(ast,{scope:'text',page:1,rect}).items.some(i=>i.text===vertical.text));
  }
  save('vertical',{cid,vertical});
});

test('PDF-K-066/084 real Agent selection, long advances, skew and negative scale survive undo/redo and reopening',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const ask=async doc=>(await ctx.query(doc,'text',selector)).items;
  const start=await ask(id),initial=positions(start);
  assert.deepEqual(start.map(r=>r.text),query(parse(sample(file))).map(r=>r.text));
  const original=measure(start,external(path));
  const picked=[];
  for(const row of start.slice(-3)){
    for(const glyph of [row.glyphs[0],row.glyphs.at(-1)]){
      const [x,y]=glyph.baseline.map((n,i)=>(n+glyph.endPoint[i])/2);
      const rect=[x-.1,y-.1,x+.1,y+.1];
      const hits=await ctx.query(id,'text',{...selector,rect});
      assert.ok(hits.items.some(r=>r.editTarget?.nodeId===row.editTarget.nodeId));
      picked.push({text:row.text,start:glyph.start,rect});
    }
  }
  const revision=(await ctx.send('document.status',{id})).revision;
  const target=start[0].editTarget;
  await ctx.tool('document_edit',{id,revision,edit:{operation:'replaceText',pageNumber:4,target,
    replacements:[{start:218,end:219,text:'T'}]}});
  for(const direction of ['commit','undo','redo']){
    if(direction!=='commit')await ctx.send('document.command',{id,direction});
    const result=await ask(id);
    assert.equal(result[0].text.slice(-3),direction==='undo'?'END':'ENT');
    assert.deepEqual(positions(result),initial);
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const doc=await ctx.send('document.open',{path,editor:true});
  const end=await ask(doc.id);
  assert.equal(end[0].text.slice(-3),'ENT');
  assert.deepEqual(positions(end),initial);
  const reopened=measure(end,external(path));
  copyFileSync(path,join(out,'metrics.pdf'));
  save('metrics',{file,original,picked,reopened,sha:sha(readFileSync(path))});
}));

test('PDF-K-086 reject reversible code with missing embedded GID, report UTF-16 ranges for every unavailable scalar',async()=>{
  const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:preview}=await (await import('./support/runtime.mjs')).engine('editing/pdfDocumentSession');
  const errors=[];
  for(const [name,value,code,expected] of [
    ['pdf-core-mokrew-k086-missing-gid-20261214-f934.pdf','北海','PDF_FONT_MISSING_GLYPH',[[1,2,'U+6D77']]],
    ['pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf','上海','PDF_FONT_UNENCODABLE',[[0,1,'U+4E0A'],[1,2,'U+6D77']]],
    ['pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf','北😀海','PDF_FONT_UNENCODABLE',[[1,3,'U+1F600'],[3,4,'U+6D77']]],
  ]){
    const s=open(name,sample(name)),before=s.ast();
    const row=read(before,{scope:'text',page:1,glyphDetails:true}).items[0];
    assert.equal(row.text,'北京');
    const cmd={operation:'replaceText',pageNumber:1,target:row.editTarget,text:value};
    for(const execute of [()=>preview(before,cmd),()=>s.apply(cmd)]){
      assert.throws(execute,err=>{
        assert.equal(err.code,code);
        assert.equal(err.unit,'UTF-16');
        assert.deepEqual(err.missing.map(m=>[m.start,m.end,m.unicode]),expected);
        errors.push({name,value,code,expected,message:err.message});
        return true;
      });
      assert.equal(s.ast(),before);
      assert.equal(s.cursor,0);
      assert.deepEqual(Buffer.from(s.serialize()),sample(name));
    }
  }
  save('missing',errors);
});
