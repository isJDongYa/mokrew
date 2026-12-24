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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { installed } from '../document-check.mjs';
import { pdfClusterVariant } from '../pdf-cluster-fixture.mjs';
import { compile, engine, fixtures, parse, read, setup, sample, save, out, sha, verifier } from './support/runtime.mjs';
import { environmentBonds } from './support/raster.mjs';
import { comparePage } from './support/compare-render.mjs';

const { readOfficeSelection } = await installed('growth.documents/dist/reference-selection.js');

async function reference(ctx, id, anchor, materialize = true) {
  let calls = 0;
  const excerpt = await readOfficeSelection(async request => {
    assert.equal(request.view, 'selection-reference');
    assert.equal(request.materialize, materialize);
    const result = (await ctx.send('document.preview', { id, ...request })).content;
    assert.deepEqual(Object.keys(result), ['text']);
    if (!materialize) assert.equal(result.text, '');
    ++calls;
    return result;
  }, {format:'pdf', ...anchor}, materialize);
  assert.equal(calls, 1);
  return excerpt;
}

const base='pdf-60-native-cid-vertical-and-cff-fonts.pdf';
const combining='pdf-core-mokrew-k082-conflict-20261214-6f4d.pdf';
const variant=options=>pdfClusterVariant(sample(base),options);

function copy(ctx,id,selection,start,end,singleRun=false){
  const anchor={format:'pdf',page:1,excerpt:'CLIENT TEXT'};
  if(singleRun){
    anchor.targets=[{type:'text',address:selection}];
    anchor.text={start,end};
  }else anchor.targets=[
    {type:'text-anchor',address:{...selection,offset:start}},{type:'text-focus',address:{...selection,offset:end}},
  ];
  return reference(ctx,id,anchor);
}

test('PDF-S03-013/014 PDF-K-I-001/005 whole-glyph references preserve literal substring results and original bytes',()=>setup(async ctx=>{
  const input=variant({ligature:true}),path=join(ctx.project,'ligature.pdf');
  writeFileSync(path,input);
  const {id}=await ctx.send('document.open',{path,editor:true});
  await ctx.send('document.mode',{id,edit:true});
  const inspect=async document=>{
    const rows=(await ctx.query(document,'text',{page:1,glyphDetails:true})).items;
    const row=rows.find(r=>r.text==='Ωffi🚀');
    assert.ok(row && row.readOnly && row.reason==='ligature');
    assert.deepEqual(row.sourceCodes.map(c=>[c.hex,c.code,c.cid,c.gid,c.unicode,c.mapping]),[
      ['41',65,100,3,'Ω','ToUnicode'],['8101',33025,101,2,'ffi','ToUnicode'],['8102',33026,102,3,'🚀','ToUnicode']]);
    assert.deepEqual(row.clusters.map(c=>[c.start,c.end,c.glyphStart,c.glyphEnd,c.byteStart,c.byteEnd]),
      [[0,1,0,1,0,1],[1,4,1,2,1,3],[4,6,2,3,3,5]]);
    const results=[];
    for(const [query,from,to,full] of [['ffi',1,4,'ffi'],['fi',2,4,'ffi'],['i🚀',3,6,'ffi🚀']]){
      const hits=await ctx.query(document,'search',{page:1,query});
      const part=hits.items[0].parts[0],{selection}=part;
      assert.deepEqual([part.start,part.end,part.text],[from,to,query]);
      assert.deepEqual([selection.start,selection.end],[1,to]);
      assert.equal(selection.nodeId,row.astSelection.nodeId);
      assert.deepEqual(part.rect,[54,250,to===4?84:106,290]);
      if(from!==1) {
        assert.equal(part.selectionAdjusted,true);
        assert.equal(part.selectionText,full);
      } else assert.equal(part.selectionAdjusted,undefined);
      for(const [start,end,singleRun] of [[1,to,false],[to,1,false],[1,to,true]])
        assert.equal(await copy(ctx,document,selection,start,end,singleRun),full);
      results.push(part);
    }
    const sel=results[0].selection;
    for(const singleRun of [true,false])for(const [a,b] of [[2,4],[1,3],[4,5],[5,6],[-1,6],[1,9]])
      await assert.rejects(copy(ctx,document,sel,a,b,singleRun),/失效|无效/u);
    return {row,results};
  };
  const before=await inspect(id);
  const state=await ctx.send('document.status',{id});
  await ctx.tool('document_edit',{id,revision:state.revision,edit:{operation:'setMetadata',values:{Title:'Cluster'}}});
  await assert.rejects(copy(ctx,id,before.row.astSelection,1,4),/失效/u);
  await ctx.send('document.command',{id,direction:'undo'});
  assert.equal(await copy(ctx,id,before.row.astSelection,1,4),'ffi');
  await ctx.send('document.command',{id,direction:'redo'});
  await assert.rejects(copy(ctx,id,before.row.astSelection,1,4),/失效/u);
  assert.deepEqual(readFileSync(path),input);
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const updated=readFileSync(path);
  assert.deepEqual(updated.subarray(0,input.length),input);
  const reopened=await inspect((await ctx.send('document.open',{path,editor:true})).id);
  assert.deepEqual(reopened.row.sourceCodes,before.row.sourceCodes);
  const other=await ctx.open(combining);
  const accent=(await ctx.query(other.id,'search',{page:1,query:'e'})).items[0].parts[0];
  assert.equal(accent.text,'e');
  assert.equal(accent.selectionText,'e\u0301');
  assert.deepEqual([accent.selection.start,accent.selection.end],[2,4]);
  for(const singleRun of [true,false]){
    assert.equal(await copy(ctx,other.id,accent.selection,2,4,singleRun),'e\u0301');
    await assert.rejects(copy(ctx,other.id,accent.selection,2,3,singleRun),/失效/u);
  }
  const saved=join(out,'ligature.pdf');
  writeFileSync(saved,updated);
  const independent=JSON.parse(execFileSync(verifier,['-c',`
import json,pikepdf,pymupdf,sys
source=sys.argv[1]
with pikepdf.open(source,attempt_recovery=False) as f:
 assert b'<006600660069>' in f.get_object(14,0).read_bytes()
 assert b'<4181018102>' in f.get_object(4,0).read_bytes()
 assert f.get_object(12,0).read_bytes()[200:206]==bytes([0,3,0,2,0,3])
with pymupdf.open(source) as d:
 assert not d.is_repaired
 text=d[0].get_text()
 assert 'Ωffi🚀' in text
 print(json.dumps({'text':text,'gid':[3,2,3]}))`,saved],{encoding:'utf8'}));
  save('anchors',{sample:sha(sample(base)),source:sha(input),saved:sha(updated),before,reopened,accent,independent});
}));

function inkBoxes(canvas) {
  const ctx = canvas.getContext('2d');
  const boxes=[];
  for(let y=0;y<288;y++){
    let low=320,high=0;
    const row=ctx.getImageData(240,canvas.height-y-1,80,1).data;
    for(let x=240;x<320;x++)if(row[(x-240)*4+3]>155 && row[(x-240)*4]<100){low=Math.min(low,x);high=x;}
    if(low>high)continue;
    const prev=boxes.at(-1);
    if(!prev||prev[3]!==y-1)boxes.push([low,y,high,y]);
    else {
      prev[0]=Math.min(low,prev[0]);
      prev[2]=Math.max(high,prev[2]);
      prev[3]=y;
    }
  }
  assert.equal(boxes.length,4);
  return boxes.reverse();
}

test('PDF-S03-015 W2 individual entries, DW2 and implicit vertical origins with punctuation mapped to unchanged outlines',async()=>{
  const records=[];
  for(const [metrics,origins,baselineYs,endYs] of [
    ['explicit',[[260,232],[259,183],[261,119],[262.25,55.5]],[268,221,159,102],[221,164,102,35]],
    ['dw2',[[259.75,221.5],[257.25,154.5],[262.25,82.5],[262.25,15.5]],[268,201,129,62],[201,134,62,-5]],
    ['default',[[259.75,224],[257.25,172],[262.25,115],[262.25,63]],[268,216,159,107],[216,164,107,55]],
  ]){
    const recordsForMetric=[];
    for(const punctuation of [false,true]){
      const bytes=variant({metrics,punctuation}),label=metrics+(punctuation?'-punctuation':'');
      const file=join(out,label+'.pdf');
      writeFileSync(file,bytes);
      const ast=parse(readFileSync(file),{strictPageTree:true,repairPageTree:false});
      const rows=read(ast,{scope:'text',page:1,glyphDetails:true},{environmentBonds}).items.filter(row=>row.writingMode===1);
      const glyphs=rows.flatMap(r=>r.glyphs),codes=rows.flatMap(r=>r.sourceCodes);
      assert.deepEqual(codes.map(c=>c.gid),[3,2,3,2]);
      assert.deepEqual(codes.slice(1,3).map(c=>c.unicode),punctuation?['、','。']:['字','🚀']);
      assert.deepEqual(glyphs.map(g=>g.origin),origins);
      assert.deepEqual(glyphs.map(g=>g.baseline),baselineYs.map(y=>[276,y]));
      assert.deepEqual(glyphs.map(g=>g.endPoint),endYs.map(y=>[276,y]));
      const {native, reference, rendered} = await comparePage(file, ast, label);
      const boxes=inkBoxes(native),expected=inkBoxes(reference);
      const errors=boxes.map((box,i)=>Math.max(...box.map((v,j)=>Math.abs(v-expected[i][j]))));
      assert.ok(Math.max(...errors)<=1);
      if(punctuation)assert.equal(rendered.native,recordsForMetric[0].raster);
      recordsForMetric.push({metrics,punctuation,file:sha(bytes),raster:rendered.native,glyphs,codes,boxes,expected,errors});
    }
    records.push(recordsForMetric);
  }
  save('vertical-metrics',{base:sha(sample(base)),records});
});

const drawing = 'pdf-18-annotation-review-and-measurement.pdf';

test('Page, object and two-page text references bind to a single revision', () => setup(async ctx => {
  const {id} = await ctx.open(drawing);
  const project = async args => (await ctx.send('document.preview', {id, ...args})).content;
  const page = async n => (await project({view:'pdf-agent-ast',selector:{scope:'selection',page:n}})).pages[0];
  const first = await page(1), second = await page(2);
  const handle = (await project({page:1})).pageSizes[0].astSelection;
  assert.ok(handle.nodeId);
  const sheet = {page:1,targets:[{type:'page',address:handle}]};
  assert.equal(await reference(ctx,id,sheet),undefined);
  await assert.rejects(reference(ctx,id,{...sheet,page:2}),/失效/u);
  const a = first.textItems.at(-1), b = second.textItems[0];
  assert.equal(a.text,'Dispatch blueprint review / 1');
  assert.equal(b.text,'Handoff review');
  const left = {...(a.editTarget ?? a.astSelection), pageNumber:1, offset:9};
  const right = {...(b.editTarget ?? b.astSelection), pageNumber:2, offset:7};
  const span = (anchor, focus) => ({page:anchor.pageNumber, targets:[
    {type:'text-anchor',address:anchor}, {type:'text-focus',address:focus}]});
  const range = span(left,right);
  const expected = 'blueprint review / 1\nHandoff';
  assert.equal(await reference(ctx,id,range,false),undefined);
  assert.equal(await reference(ctx,id,range),expected);
  assert.equal(await reference(ctx,id,span(right,left)),expected);
  const annotation = {page:1,targets:[{type:'annotation',address:{id:'annot:14:0'}}]};
  assert.equal(await reference(ctx,id,annotation),undefined);
  for (const invalid of [
    {...range,targets:range.targets.slice(0,1)}, {...range,targets:[...range.targets,range.targets[1]]},
    span(left,{...right,pageNumber:3}), span(left,{...right,revision:right.revision+1}),
    span({...left,documentId:'other'},right), span({...left,offset:3000},right),
    {...annotation,page:2}, {...sheet,rect:{x:0,y:0,width:-1,height:1}}
  ]) await assert.rejects(reference(ctx,id,invalid,false),/失效/u);
  save('page-reference',{range,expected,sheet,annotation});
}));

test('Annotation positions and pixels through undo, redo and cold reopen', async () => {
  const { createPdf2DocumentSession } = await engine('editing/pdfDocumentSession');
  const original = sample(drawing), source = join(fixtures,drawing);
  const session = createPdf2DocumentSession(source, original, {environmentBonds});
  async function drawingState(file, ast, phase, moved) {
    const {page, native, reference, rendered} = await comparePage(file, ast, phase);
    const rectangle = id => page.annotations.find(item => item.id === id).rect;
    assert.deepEqual(rectangle('annot:14:0'), moved ? [320,258,414,313] : [399,359,493,414]);
    assert.deepEqual(rectangle('annot:12:0'), [493,612,517,636]);
    const red = [204,51,38], white = [255,255,255];
    for (const canvas of [native,reference]) {
      assert.deepEqual([canvas.width,canvas.height],[612,792]);
      for (const [x,y,color] of [[400,385,moved ? white : red],[320,284,moved ? red : white]]) {
        const rgba = canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data;
        const alpha = rgba[3]/255;
        assert.ok(color.every((v,i) => Math.abs(v-rgba[i]*alpha-255*(1-alpha)) <= 17),
          JSON.stringify({phase,x,y,color,actual:[...rgba]}));
      }
    }
    return rendered;
  }
  try {
    const before = await drawingState(source,session.ast(),'original',false);
    assert.equal(session.apply({kind:'pdf.moveAnnotation',pageNumber:1,annotationId:'annot:14:0',x:320,y:258}).changed,true);
    const edited = session.ast();
    assert.equal(session.undo(),true);
    assert.deepEqual(session.serialize(),original);
    assert.deepEqual(await drawingState(source,session.ast(),'undone',false),before);
    assert.equal(session.redo(),true);
    assert.equal(session.ast(),edited);
    const bytes = Buffer.from(session.serialize()), path = join(out,'annotation.pdf');
    assert.deepEqual(bytes,Buffer.from(compile(edited)));
    assert.deepEqual(bytes.subarray(0,original.length),original);
    writeFileSync(path,bytes);
    const after = await drawingState(path,parse(readFileSync(path)),'reopened',true);
    assert.deepEqual(readFileSync(source),original);
    save('annotation',{before,after,source:sha(original),saved:sha(bytes)});
  } finally { session.close(); }
});
