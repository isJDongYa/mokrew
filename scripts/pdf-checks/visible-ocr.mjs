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
import { fixtures, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { writeFileSync, readFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';

const fixture='pdf-24-editable-scan-register.pdf';
const rotated={operation:'setPageGeometry',pageNumber:2,mediaBox:[-80,-65,792,612],cropBox:[-55,-40,774,596]};
const access=({send,query,tool},id)=>{
  const status=()=>send('document.status',{id});
  const project=async params=>(await send('document.preview',{id,...params})).content;
  const edit=async command=>tool('document_edit',{id,revision:(await status()).revision,edit:command});
  const recognize=(page,languages,region)=>project({view:'ocr',page,languages,...(region?{region}:{})});
  const text=async(page,sourceType)=> (await query(id,'text',{page,...(sourceType?{sourceType}:{})})).items;
  const history=direction=>send('document.command',{id,direction});
  const persist=()=>send('document.save',{id});
  return {status,project,edit,recognize,text,history,persist};
};
const scope=[130,40,182,166];
const verify=(code,...files)=>JSON.parse(execFileSync(verifier,['-c',
  'import pymupdf,hashlib,sys,json,pikepdf\n'+code,...files],{encoding:'utf8'}));
const saved=(name,path)=>{
  const dest=join(out,name+'.pdf');
  writeFileSync(dest,readFileSync(path));
  return dest;
};
test('PDF-K-061/164 OCR inside a user-space region of a negative-origin 90 degree scan with UserUnit 1.25',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(fixture);
  const doc=access(ctx,id);
  await doc.edit(rotated);
  await doc.history('undo');
  await doc.history('redo');
  await doc.persist();
  const before=saved('negative-base',path);
  const selected=await doc.recognize(2,['zh-Hans'],scope);
  const hints=await ctx.query(id,'ocr-candidates',{page:2});
  assert.deepEqual(hints.details.userToPage,[0,-1.25,1.25,0,50,967.5]);
  assert.equal(hints.details.rotation,90);
  assert.equal(hints.items.length,1);
  const line=hints.items[0];
  assert.equal(line.text,'箱号归零');
  assert.ok(line.words?.length>=2);
  for(const {rect:[x0,y0,x1,y1]} of [line,...line.words]){
    const user=[(967.5-y1)/1.25,(x0-50)/1.25,(967.5-y0)/1.25,(x1-50)/1.25];
    assert.ok(user[0]>=scope[0] && user[1]>=scope[1] && user[2]<=scope[2] && user[3]<=scope[3]);
  }
  const bad={pageNumber:2,region:selected.region,runs:[{...line,rect:[95,755,237,790]}]};
  const layer=page=>({operation:'writeOcrTextLayer',pages:[page]});
  const initial=await doc.status();
  await assert.rejects(doc.edit(layer(bad)),/geometry|范围|区域/u);
  assert.equal((await doc.status()).cursor,initial.cursor);
  await doc.edit(layer(selected));
  const check=async()=>{
    assert.deepEqual((await doc.text(2)).map(r=>r.text),[line.text]);
    const [hidden]=await doc.text(2,'ocr-hidden');
    assert.ok(Math.abs(hidden.x-line.rect[0])<.1 && Math.abs(hidden.y-line.rect[1])<.1);
    assert.equal(hidden.glyphOutlineStatus,'not-painted');
  };
  await check();
  await doc.history('undo');
  assert.equal((await doc.text(2)).length,0);
  await doc.history('redo');
  await check();
  await doc.persist();
  const after=saved('negative-layer',path);
  const fresh=parse(readFileSync(after));
  const matches=read(fresh,{scope:'search',page:2,query:line.text,space:'user',rect:scope});
  assert.equal(matches.items.length,1);
  assert.equal(read(fresh,{scope:'text',page:2,space:'user',rect:[0,0,50,24]}).items.length,0);
  const proof=verify(`a,b=[pymupdf.open(p) for p in sys.argv[1:]]
stamp=lambda p:hashlib.sha256(p.get_pixmap().samples).hexdigest()
assert len(a)==len(b)==3 and all(stamp(l)==stamp(r) for l,r in zip(a,b))
p=b[1]
assert p.rotation==90 and min(p.mediabox)<0 and p.get_text().strip()=='箱号归零'
assert all('箱号归零' not in b[i].get_text() for i in [0,2])
print(json.dumps({'size':list(p.rect),'hit':[list(r) for r in p.search_for('箱号归零')],'sameRaster':stamp(p)}))`,before,after);
  assert.equal(proof.hit.length,1);
  const [x0,y0,x1,y1]=proof.hit[0];
  const canonical=[proof.size[2]-y1,proof.size[3]-x1,proof.size[2]-y0,proof.size[3]-x0];
  assert.ok(canonical.every((n,i)=>Math.abs(n-line.rect[i])<.05));
  proof.canonical=canonical;
  save('negative',{fixture,rotated,scope,hints,match:matches.items[0],proof});
}));
test('PDF-K-168 complex background is refused in both planning and writing, original is retained',()=>setup(async ctx=>{
  const name='pdf-ui-visual-native-backgrounds-20261210.pdf';
  const {id,path}=await ctx.open(name);
  const doc=access(ctx,id);
  const edit={operation:'writeOcrEditableBlocks',pages:[{pageNumber:1,
    runs:[{text:'Changed',confidence:1,rect:[33,153,261,211],background:[1,1,1],color:[0,0,0]}]}]};
  const initial=await doc.status();
  await assert.rejects(doc.project({view:'ocr-block-prepare',pages:edit.pages}),/背景复杂/u);
  await assert.rejects(ctx.tool('document_edit',{id,revision:initial.revision,previewOnly:true,edit}),/背景复杂/u);
  await assert.rejects(doc.edit(edit),/背景复杂/u);
  await assert.rejects(ctx.send('document.command',{id,command:{kind:'pdf.writeOcrEditableBlocks',pages:edit.pages}}),/背景复杂/u);
  assert.equal((await doc.status()).cursor,initial.cursor);
  assert.deepEqual(readFileSync(path),sample(name));
  save('ocr-background',{name,region:edit.pages[0].runs[0].rect,retained:sha(sample(name))});
}));

test('PDF-K-168 English and CJK editable blocks rebuild glyphs and colors, survive save and can be edited again after reopen',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(fixture);
  const doc=access(ctx,id);
  const entries=[],recognition=[];
  for(const [page,language,label] of [[1,'en-US','EDITABLE beam ABC-24'],[2,'zh-Hans','箱号归零']]){
    const raw=await doc.recognize(page,[language]);
    const line=raw.runs.find(r=>page===2 ? r.text.endsWith('号归零') : r.text===label);
    assert.ok(line,JSON.stringify(raw.runs.map(r=>r.text)));
    const audit={page,language,label,observed:line.text,confidence:line.confidence,region:line.rect,corrected:line.text!==label};
    recognition.push(audit);
    console.log('Vision ground truth',JSON.stringify(audit));
    entries.push({pageNumber:page,candidateId:raw.candidateId,runs:[{...line,text:label}]});
  }
  const initial=await doc.status();
  const missing=structuredClone(entries);
  missing[0].runs[0].text=String.fromCodePoint(0x10fffd);
  const make=pages=>({operation:'writeOcrEditableBlocks',pages});
  await assert.rejects(doc.edit(make(missing)),/outline font/u);
  assert.equal((await doc.status()).cursor,initial.cursor);
  const plan=await doc.project({view:'ocr-block-prepare',pages:entries});
  assert.ok(plan.command.glyphs.E.path.length>4 && plan.command.glyphs['箱'].path.length>30);
  const forged=structuredClone(plan.edit);
  forged.pages[0].runs[0].background=[1,0,0];
  forged.glyphs.E.path=[];
  await doc.edit(forged);
  const visible=async(d,page,text)=>{
    const items=await d.text(page,'ocr-editable');
    assert.equal(items.length,1);
    assert.equal(items[0].text,text);
    assert.ok(items[0].ocrBlock.ref);
    assert.notEqual(items[0].glyphOutlineStatus,'not-painted');
    assert.equal((await d.text(page,'ocr-hidden')).length,0);
    return items[0].ocrBlock.ref;
  };
  await visible(doc,1,'EDITABLE beam ABC-24');
  await doc.history('undo');
  assert.equal((await doc.text(1,'ocr-editable')).length,0);
  await doc.history('redo');
  await visible(doc,2,'箱号归零');
  await doc.persist();
  const first=saved('visible',path);
  await ctx.send('document.discard',{id});
  const reopened=(await ctx.send('document.open',{path,editor:true})).id;
  await ctx.send('document.mode',{id:reopened,edit:true});
  const next=access(ctx,reopened);
  const expected=['Verified beam TÜV-24','归档箱号已复核'];
  for (const [index,entry] of entries.entries()){
    const page=entry.pageNumber;
    const from=entry.runs[0].text,to=expected[index];
    const blockRef=await visible(next,page,from);
    await next.edit({operation:'editOcrBlock',pageNumber:page,blockRef,text:to});
    await visible(next,page,to);
    await next.history('undo');
    await visible(next,page,from);
    await next.history('redo');
    await visible(next,page,to);
  }
  await next.persist();
  const second=saved('edited',path);
  const a=parse(readFileSync(second));
  for(const [i,label] of expected.entries()){
    assert.deepEqual(read(a,{scope:'text',sourceType:'ocr-editable',page:i+1}).items.map(i=>i.text),[label]);
  }
  const proof=verify(`a,b,c=[pymupdf.open(p) for p in sys.argv[1:4]]
def images(d):return [[hashlib.sha256(d.xref_stream(i[0])).hexdigest() for i in p.get_images()] for p in d]
assert images(a)==images(b)==images(c)
for i,name in enumerate(sys.argv[4:]):
 assert c[i].get_text().strip()==name,repr(c[i].get_text())
 assert c[i].get_pixmap().samples!=a[i].get_pixmap().samples
assert c[2].get_pixmap().samples==a[2].get_pixmap().samples
with pikepdf.open(sys.argv[2]) as f:
 block=next(s for s in f.pages[0].Contents if s.get('/MokrewOCRText'))
 assert list(map(float,block.MokrewOCRBackground))!=[1,0,0]
print(json.dumps(dict(images=images(c),texts=[p.get_text() for p in c])))`,join(fixtures,fixture),first,second,...expected);
  save('visible-ocr',{fixture,entries,recognition,expected,proof});
}));
