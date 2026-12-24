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
import { execFileSync } from 'node:child_process';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
const file='pdf-core-mokrew-k095-rise-lines-20261214-ff36.pdf';
const byName=(rows,text)=>rows.find(i=>i.text===text);
const signature=rows=>rows.map(r=>[r.text,r.x,r.y,r.width,r.fontName,r.fontSize]).sort((a,b)=>b[2]-a[2]||a[1]-b[1]);
const style=run=>[run.fontName,run.fontSize,run.style,run.transform.slice(0,4)];
const expected=[
  ['AA ',48,655],['BB',48,631],['CC ',48,520],['DD',48,496],['BOLD',48,352],['Xink',97,352],['2',140.2,374],
  ['j',153.4,334],['BIG',165.4,352],['Stable footer 095',48,65],
];
function check(rows){
  for(const [text,x,y] of expected){
    const row=byName(rows,text);
    assert.ok(row&&Math.abs(row.x-x)<.002&&Math.abs(row.y-y)<.002,JSON.stringify([text,x,y,signature(rows)]));
  }
  assert.equal(rows.length,expected.length);
}
test('PDF-K-091/095 constrained mixed lines, rise and 40 pt type share the draft, active AST and print projection',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const read=async doc=>(await ctx.query(doc,'text',{page:1,glyphDetails:true,order:'drawing'})).items;
  const view=async(doc,request={})=>(await ctx.send('document.preview',{id:doc,page:1,textHitGeometry:true,...request})).content.pages[0];
  const status=()=>ctx.send('document.status',{id});
  const first=await read(id),initial=await status(),base=await view(id);
  assert.equal(first[0].width,48);
  assert.equal(first[1].width+first[2].width,48);
  const change=(key,text,runTexts,options={})=>({operation:'setTextBlockGeometry',target:byName(first,key).editTarget,
    text,pageNumber:1,runTexts,...options});
  const editAgent=(edit,previewOnly=false)=>ctx.tool('document_edit',{id,revision:initial.revision,edit,previewOnly});
  const over=change('BOLD','BOLDXink2jBIG',['BOLD','Xink','2','j','BIG'],{width:290,height:48});
  for(const previewOnly of [true,false])await assert.rejects(editAgent(over,previewOnly),/高度/);
  const overflow=change('AA B','AA\nBB\nCC\nDD\nEE\nFF\nGG',undefined,{width:48,height:220});
  for (const p of [true,false])await assert.rejects(editAgent(overflow,p),/相邻文字/);
  assert.deepEqual(await status(),initial);
  assert.deepEqual(await read(id),first);
  const min=byName(base.textBlocks,'BOLDink2jBIG').minimumHeight;
  assert.ok(Math.abs(min-62.44)<.002);
  const edits=[change('AA B','AA BB'),change('CC ','CC DD',['CC ','DD']),{...over,height:72}];
  const linePlans=[];
  for(const edit of edits.slice(0,2)){
    const draft=await view(id,{view:'inline-text-draft',edit});
    const line=edit.text.startsWith('AA')?0:2;
    for(const [text,x,y] of expected.slice(line,line+2)) {
      const item=byName(draft.textItems,text);
      assert.deepEqual([item?.x,item?.y],[x,y]);
    }
    linePlans.push(signature(draft.textItems));
  }
  const batch={operation:'batch',pageNumber:1,edits};
  const prediction=(await editAgent(batch,true)).content;
  assert.equal(prediction.canCompile,true);
  assert.deepEqual(await status(),initial);
  assert.deepEqual(readFileSync(path),sample(file));
  await editAgent(batch);
  const active=await read(id);
  check(active);
  for(const text of ['BOLD','Xink','2','j','BIG','Stable footer 095'])
    assert.deepEqual(style(byName(active,text)),style(byName(first,text==='Xink'?'ink':text)));
  const printing=await view(id,{print:true});
  check(printing.textItems);
  assert.deepEqual(signature(printing.textItems),signature(active));
  for(const direction of ['undo','redo']){
    await ctx.send('document.command',{id,direction});
    assert.deepEqual(signature(await read(id)),signature(direction==='undo'?first:active));
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const doc=await ctx.send('document.open',{path,editor:true});
  const reopened=await read(doc.id);
  check(reopened);
  assert.deepEqual(signature(reopened),signature(active));
  const actual=await view(doc.id,{print:true});
  assert.deepEqual(signature(actual.textItems),signature(active));
  const blocks=(await view(doc.id)).textBlocks;
  for(const [text,y] of [['AA BB',655],['CC DD',520],['BOLDXink2jBIG',352]]){
    const block=byName(blocks,text);
    assert.ok(block.bounds[1]<y && block.bounds[3]>y);
  }
  const ext=JSON.parse(execFileSync(verifier,['-c',`import pymupdf as m,sys,json
doc=m.open(sys.argv[1]);p=doc[0]
print(json.dumps([[chr(c[0]),c[2][0],p.rect.height-c[2][1]] for span in p.get_texttrace() for c in span["chars"]]))`,path],{encoding:'utf8'}));
  const reference=reopened.flatMap(row=>row.glyphs.map(g=>[row.text.slice(g.start,g.end),...g.origin]));
  assert.equal(ext.length,reference.length);
  const error=Math.max(...ext.map(([c,x,y],n)=>{
    assert.equal(c,reference[n][0]);
    return Math.hypot(x-reference[n][1],y-reference[n][2]);
  }));
  assert.ok(error<.01);
  copyFileSync(path,join(out,'lines.pdf'));
  save('lines',{file,min,expected,linePlans,first:signature(first),active:signature(active),reopened:signature(reopened),
    print:signature(actual.textItems),bounds:blocks.map(b=>[b.text,b.bounds,b.minimumHeight]),ext,error,sha:sha(readFileSync(path))});
}));
