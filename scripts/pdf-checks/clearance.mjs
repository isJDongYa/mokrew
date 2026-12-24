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
import { engine, out, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
const file='pdf-core-mokrew-k099-text-clearance-20261214-ba49.pdf';
const {previewPdfDocumentAstCommand:preview,createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const selector={page:1,order:'drawing',glyphDetails:true};
const query=ast=>read(ast,{scope:'text',...selector}).items;
const original=sample(file);
const command=(row,text)=>({operation:'replaceText',flow:'inline',target:row.editTarget,pageNumber:1,text});
const cases={AA:'相邻文字',BB:'矢量图形',CC:'矢量图形',DD:'图片',EE:'页面边界',FF:'批注或表单域',HH:'相邻文字'};
test('PDF-K-099 geometric conflict tests including rotated, skewed, dependent and background objects',()=>{
  const session=open(file,original),base=session.ast();
  const entries=query(base),conflicts=[];
  for(const [text,kind] of Object.entries(cases)){
    const row=entries.find(r=>r.text===text);
    const index=entries.indexOf(row);
    const safe=preview(base,command(row,'WWWW'));
    assert.equal(query(safe)[index].width,text==='DD'?Math.hypot(48,12):48);
    assert.equal(query(safe)[index].glyphs.reduce((sum,g)=>sum+g.nativeAdvance,0),48);
    for(const execute of [cmd=>preview(base,cmd),cmd=>session.apply(cmd)]){
      assert.throws(()=>execute(command(row,'WWWWW')),e=>{
        assert.equal(e.code,'PDF_TEXT_COLLISION');
        assert.equal(e.conflict.obstacle.kind,kind);
        const n=text==='HH'?5:4;
        assert.deepEqual([e.conflict.start,e.conflict.end],[n,n+1]);
        assert.match(e.message,/缩短.*调整文本框/);
        conflicts.push({text,reason:e.message,...e.conflict});
        return true;
      });
      assert.equal(session.ast(),base);
      assert.equal(session.cursor,0);
      assert.deepEqual(Buffer.from(session.serialize()),original);
    }
  }
  const shade=entries.find(r=>r.text==='GG');
  const allowed=query(preview(base,command(shade,'WWWWW')));
  assert.equal(allowed.find(r=>r.text==='WWWWW').width,60);
  assert.deepEqual(allowed.find(r=>r.text==='SAFE').rect,entries.find(r=>r.text==='SAFE').rect);
  save('obstacles',{file,conflicts});
});

test('PDF-K-099 Agent rejects overflow before publication, accepts four glyphs and reopens precise placement',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const ask=async doc=>(await ctx.query(doc,'text',selector)).items;
  const rows=await ask(id);
  const status=()=>ctx.send('document.status',{id});
  const initial=await status();
  const invalid=command(rows.find(r=>r.text==='CC'),'WWWWW');
  for (const previewOnly of [true,false]){
    await assert.rejects(ctx.tool('document_edit',{id,revision:initial.revision,previewOnly,edit:invalid}),/4–5.*矢量图形/);
    assert.deepEqual(await status(),initial);
    assert.deepEqual(await ask(id),rows);
  }
  const edits=rows.filter(r=>cases[r.text]||r.text==='GG').map(r=>command(r,r.text==='GG'?'WWWWW':'WWWW'));
  await ctx.tool('document_edit',{id,revision:initial.revision,edit:{operation:'batch',edits}});
  const expected=rows.map(r=>[cases[r.text]?'WWWW':r.text==='GG'?'WWWWW':r.text,r.x+(r.text==='J'?24:0),r.y,r.fontSize]);
  const check=items=>items.map(r=>[r.text,r.x,r.y,r.fontSize]);
  for (const direction of ['commit','undo','redo']) {
    if (direction!=='commit')await ctx.send('document.command',{id,direction});
    assert.deepEqual(check(await ask(id)),direction==='undo'?check(rows):expected);
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const doc=await ctx.send('document.open',{path,editor:true});
  assert.deepEqual(check(await ask(doc.id)),expected);
  const trace=JSON.parse(execFileSync(verifier,['-c',`import pymupdf as m,sys,json
p=m.open(sys.argv[1])[0]
print(json.dumps([[chr(c[0]),c[2][0],842-c[2][1]] for span in p.get_texttrace() for c in span['chars'] if c[0]==87]))`,path],{encoding:'utf8'}));
  assert.equal(trace.length,33);
  for(let i=0;i<4;i++){
    assert.ok(trace.some(([_,x,y])=>x===300&&y===500+i*12));
    assert.ok(trace.some(([_,x,y])=>x===40+i*12&&y===470+i*3));
  }
  save('saved',{file,expected,trace,sha:sha(readFileSync(path))});
  copyFileSync(path,join(out,'fit.pdf'));
}));
