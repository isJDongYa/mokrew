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
import { engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';

const boxes={MediaBox:[0,0,480,380],CropBox:[8,8,472,372],BleedBox:[24,27,453,350],
  TrimBox:[35,40,445,340],ArtBox:[52,54,431,318]};
const marks='pdf-76-print-marks-and-tagged-destinations.pdf';
const inherited='pdf-35-canal-survey-page-tree.pdf';
const overlap='pdf-ui-overlap-routing-20261210.pdf';
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const boxKey=key=>key[0].toLowerCase()+key.slice(1);
test('PDF-K-062 all five native page dictionaries, origin, print window, crop and actual saved dimensions',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(marks);
  const status=()=>ctx.send('document.status',{id});
  const initial=await status();
  const before=await ctx.query(id,'page',{page:1});
  const plain=await ctx.send('document.preview',{id,page:1});
  const first=plain.content.pages[0].textItems[0];
  assert.equal(first.x,40);
  const selected=await ctx.query(id,'text',{page:1,rect:[first.x,first.y,first.x+10,first.y+10]});
  assert.equal(selected.items[0].text,first.text);
  const observations=[];
  for(const [key,rect] of Object.entries(boxes)){
    assert.equal(before.boxes[key].kind,'explicit');
    assert.deepEqual(before.boxes[key].rect,rect);
    const printBox=boxKey(key);
    const print=await ctx.send('document.preview',{id,page:1,print:true,printBox});
    const page=print.content.pages[0];
    assert.deepEqual([page.width,page.height],[rect[2]-rect[0],rect[3]-rect[1]]);
    assert.equal(page.textItems[0].x,48-rect[0]);
    assert.deepEqual(print.content.astRevision,plain.content.astRevision);
    assert.deepEqual(page.mediaBox,boxes.MediaBox);
    observations.push({printBox,size:[page.width,page.height],anchor:page.textItems[0].x});
  }
  await assert.rejects(ctx.send('document.preview',{id,page:1,print:true,printBox:'unknown'}),/页面框/);
  assert.deepEqual(await ctx.query(id,'page',{page:1}),before);
  assert.deepEqual(await status(),initial);
  assert.equal(sha(readFileSync(path)),sha(sample(marks)));
  const extra=read(parse(sample(inherited)),{scope:'page',page:1}).boxes;
  assert.deepEqual([extra.MediaBox,extra.CropBox].map(i=>[i.kind,i.source.objectRef.objectNumber]),[['inherited',21],['inherited',7]]);
  for(const k of ['TrimBox','BleedBox','ArtBox']){
    assert.equal(extra[k].kind,'default');
    assert.equal(extra[k].source.defaultFrom,'CropBox');
    assert.deepEqual(extra[k].rect,extra.CropBox.rect);
  }
  const doc=open(marks,sample(marks)),beforeCrop=doc.ast();
  const cropped=[32,34,445,341];
  assert.ok(doc.apply({operation:'setPageGeometry',pageNumber:1,cropBox:cropped}).changed);
  const dirty=doc.ast();
  doc.undo();assert.equal(doc.ast(),beforeCrop);
  doc.redo();assert.equal(doc.ast(),dirty);
  const dest=join(out,'crop.pdf');
  writeFileSync(dest,doc.serialize());
  const reopened=parse(readFileSync(dest)),after=read(reopened,{scope:'page',page:1}).boxes;
  const recorded=JSON.parse(execFileSync(verifier,['-c',`import pikepdf as p,json,sys
with p.open(sys.argv[1],inherit_page_attributes=False,attempt_recovery=False) as doc:
 print(json.dumps({k:list(doc.pages[0].obj['/'+k]) for k in ['CropBox','MediaBox','TrimBox','BleedBox','ArtBox']}))`,dest]));
  for(const [key,rect] of Object.entries({...boxes,CropBox:cropped})){
    assert.deepEqual(after[key].rect,rect);
    assert.deepEqual(recorded[key],rect);
  }
  save('boxes',{marks,inherited,before:before.boxes,extra,observations,after,sha:sha(readFileSync(dest))});
}));

test('PDF-K-067 same overlapping point has four candidates, five intents, rotated and offset user coordinates',()=>setup(async ctx=>{
  const {id}=await ctx.open(overlap);
  const base=await ctx.send('document.status',{id});
  const wants={read:'link',text:'text',annotate:'annotation',fill:'field',design:'field'};
  const list=async(point,intent)=>ctx.query(id,'page',{page:1,point,intent});
  const {hit:first}=await list([94,235]);
  assert.deepEqual(first.candidates.map(c=>c.kind),['annotation','link','field','text']);
  assert.deepEqual(first.candidates.map(c=>c.id),['annot:19:0','annot:8:0','annot:5:0','pdf:content:17:0:0:op:16']);
  const selected=[];
  for(const [intent,wanted] of Object.entries(wants)){
    const {hit}=await list([94,235],intent);
    const choice=await ctx.query(id,'selection',{page:1,point:[94,235],intent,space:'page'});
    assert.equal(choice.scope,'selection');
    assert.equal(choice.page,1);
    assert.equal(choice.origin.revision,base.revision);
    assert.deepEqual(choice.hit,hit);
    assert.ok(choice.pageId && choice.documentId);
    assert.doesNotMatch(JSON.stringify(choice),/textItems|formFields|Same place|Original|resourceId|https?:/);
    selected.push(choice);
    assert.deepEqual(hit.candidates,first.candidates);
    assert.equal(hit.selected,hit.candidates.find(c=>c.kind===wanted).id);
  }
  for(const args of [{},{point:[94,235]},{intent:'fill'},{point:[94,235],intent:'fill',rect:[0,0,10,10]}])
    await assert.rejects(ctx.query(id,'selection',{page:1,...args}),/点选/u);
  const plan={scope:'selection',page:1,point:[94,235],space:'user',intent:'fill'};
  const disk=await ctx.tool('document_read',{path:base.path,pdf:plan});
  assert.equal(disk.content.origin.kind,'saved');
  assert.equal(disk.content.hit.selected,null);
  assert.deepEqual((await list([0,0])).hit.candidates,[]);
  assert.deepEqual(await ctx.send('document.status',{id}),base);
  const doc=open(overlap,sample(overlap));
  assert.ok(doc.apply({operation:'setPageGeometry',pageNumber:1,rotation:90,cropBox:[40,80,480,345]}).changed);
  const tree=doc.ast(),query=(p,space)=>read(tree,{scope:'page',page:1,point:p,space,intent:'fill'}).hit;
  const rotated=query([94,235],'user');
  assert.deepEqual(rotated.point,[155,386]);
  assert.deepEqual(rotated,query(rotated.point,'page'));
  assert.deepEqual(rotated.candidates.map(c=>c.id),first.candidates.map(c=>c.id));
  assert.equal(rotated.selected,'annot:5:0');
  const widget=rotated.candidates.find(c=>c.kind==='field');
  const annotations=read(tree,{scope:'annotations',page:1,rect:[154,385,156,387]});
  assert.equal(annotations.items.length,3);
  assert.deepEqual(annotations.items[0].rect,widget.rect);
  const denied=read(tree,{scope:'page',page:1,intent:'fill',point:rotated.point},{readOnly:true});
  assert.equal(denied.hit.selected,null);
  assert.throws(()=>read(tree,{scope:'page',page:1,point:[NaN,1]}));
  doc.undo();doc.redo();assert.equal(doc.ast(),tree);
  const output=join(out,'overlap-rotated.pdf');
  writeFileSync(output,doc.serialize());
  const after=read(parse(readFileSync(output)),{scope:'page',page:1,point:rotated.point,intent:'fill'});
  assert.deepEqual(after.hit,rotated);
  save('hits',{overlap,first,rotated,wants,selected,disk:disk.content,sha:sha(readFileSync(output))});
}));
