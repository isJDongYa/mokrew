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
import { raster, environmentBonds, canvas as surfaceKit } from './support/raster.mjs';
import { engine, out, parse, read, sample, save, setup, sha } from './support/runtime.mjs';
import { installed } from '../document-check.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { pathHitFixture, targets } from '../pdf-path-hit-fixture.mjs';
const { createCanvas, loadImage } = surfaceKit;

const nested='pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf';
const shared='pdf-84-shared-form-instance-resources.pdf';
const layers='pdf-12-presentation-layers.pdf';
const clipped='pdf-29-shared-image-and-soft-mask.pdf';
const atlas='pdf-39-native-graphics-operator-atlas.pdf';
const {applyPdfDocumentAstMutation,compilePdfDocumentAst}=await engine('document/pdfDocumentAst');
const {pdfDict,pdfRef,maxPdfObjectNumber}=await installed('document/dist/pdf/syntax/pdfObjectValues.js');

function letterClip() {
  return withPageStreams([
    'q BT /F1 90 Tf 7 Tr 48 105 Td (O) Tj\n',
    '140 0 Td (O) Tj ET 1 0 0 rg 0 0 300 200 re f Q\n',
    '0 0 1 RG 6 w 32 230 m 180 330 l S\n',
  ]);
}

test('PDF point selection follows round and square stroke ends and the bevel join',()=>setup(async ctx=>{
  const bytes=withPageStreams([
    'q 20 w 1 J 50 70 m 130 70 l S Q\n',
    'q 20 w 2 J 50 120 m 130 120 l S Q\n',
    'q 20 w 2 j 50 170 m 130 170 l 130 230 l S Q\n',
  ]);
  const file=join(ctx.project,'stroke-styles.pdf');
  writeFileSync(file,bytes);
  const {id}=await ctx.send('document.open',{path:file,editor:true});
  for (const [x,y,expected] of [[44,70,1],[42,78,0],[42,128,1],[39,120,0],[134,167,1],[138,162,0]]) {
    const {items}=await ctx.query(id,'objects',{page:1,point:[x,y]});
    assert.equal(items.length,expected,'stroke at '+x+','+y);
  }
}));

function withPageStreams(text) {
  const base=parse(sample(atlas)),page=base.model.getPageTree().pages[0],at=maxPdfObjectNumber(base.model)+1;
  const streams=text.map((text,i)=>({ref:pdfRef(at+i),value:{kind:'stream',dict:pdfDict({}),data:Buffer.from(text,'latin1')}}));
  const value=pdfDict({...page.dict.entries,Contents:streams.map(s=>s.ref)});
  return compilePdfDocumentAst(applyPdfDocumentAstMutation(base,{objects:[...streams,{ref:page.pageRef,value}]}));
}

test('PDF-K-A-005 PDF-K-G-004 distinguish a resource definition, repeated paint paths and the leaf in nested form calls',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(nested);
  const original=await ctx.send('document.status',{id});
  const rows=(await ctx.query(id,'objects',{page:1,lastPage:2})).items.filter(row=>row.type==='image');
  assert.deepEqual(rows.map(row=>row.definitionHandle.nodeId),['pdf:object:7:0','pdf:object:7:0','pdf:object:8:0','pdf:object:7:0']);
  const placements=rows.filter(row=>row.definitionHandle.nodeId==='pdf:object:7:0');
  assert.deepEqual(placements.map(row=>row.page),[1,1,2]);
  assert.equal(new Set(placements.map(row=>row.occurrenceId)).size,3);
  const hits=[];
  for(const [index,{page,pageId,rect,definitionHandle,occurrenceHandle,occurrenceId}] of placements.entries()){
    assert.deepEqual(definitionHandle,placements[0].definitionHandle);
    const point=[rect[0]+20,rect[1]+20];
    const reply=await ctx.query(id,'objects',{pageId,point});
    assert.deepEqual(reply.coverage[0].point,point);
    assert.equal(reply.items.length,1);
    const [hit]=reply.items;
    assert.equal(hit.occurrenceId,occurrenceId);
    assert.equal(hit.page,page);
    assert.deepEqual(hit.occurrenceHandle,occurrenceHandle);
    const chain=hit.item.formPath;
    assert.deepEqual(chain.calls.map(c=>[c.formName,c.streamObjectNumber,c.operatorIndex,c.streamIndex]),
      [['Outer',page===1?5:6,index===1?6:2,0],['Inner',9,2,0]]);
    assert.equal(chain.leaf.imageObjectNumber,7);
    assert.equal(chain.leaf.streamObjectNumber,10);
    assert.equal(chain.leaf.nodeId,occurrenceHandle.nodeId);
    assert.deepEqual(hit.item.hitClips.length,2);
    for(const node of [...chain.calls,chain.leaf]){
      const result=await ctx.query(id,'node',{nodeId:node.nodeId});
      assert.equal(result.node.operator,'Do');
      assert.equal(result.ref.objectNumber,node.streamObjectNumber);
    }
    const blank=await ctx.query(id,'objects',{page,point:[rect[2]+3,point[1]]});
    assert.equal(blank.items.length,0,'a form bounding box alone does not hit its clipped image');
    hits.push({hit,blank});
  }
  const local=await ctx.query(id,'objects',{page:1,point:[18,18]});
  assert.equal(local.items[0].item.name,'I');
  assert.equal(local.items[0].definitionHandle.nodeId,'pdf:object:8:0');
  assert.equal(hits[0].hit.item.name,'I');
  assert.deepEqual(await ctx.send('document.status',{id}),original);
  assert.deepEqual(readFileSync(path),sample(nested));
  const other=await ctx.open(shared);
  const panels=[];
  for(const [x,streamIndex] of [[110,0],[257,2]]){
    const scope={page:1,point:[x,178]};
    const reply=await ctx.query(other.id,'objects',scope);
    assert.deepEqual(reply.items.map(i=>i.item.source.streamObjectNumber),[8,6]);
    assert.deepEqual(reply.items[0].item.source.formPath.calls.map(call=>call.formObjectNumber),[6,8]);
    assert.equal(reply.items[0].item.source.formPath.calls[0].streamIndex,streamIndex);
    assert.ok(reply.items[0].item.source.paintOrder>reply.items[1].item.source.paintOrder);
    const first=await ctx.query(other.id,'objects',{...scope,limit:1});
    assert.ok(first.nextCursor);
    const second=await ctx.query(other.id,'objects',{...scope,limit:1,cursor:first.nextCursor});
    assert.deepEqual([...first.items,...second.items],reply.items);
    await assert.rejects(ctx.query(other.id,'objects',{...scope,point:[x+1,178],limit:1,cursor:first.nextCursor}),/游标/u);
    panels.push(reply);
  }
  assert.deepEqual(readFileSync(other.path),sample(shared));
  save('calls',{nested,original:sha(sample(nested)),hits,local,shared,other:sha(sample(shared)),panels});
}));

test('PDF-K-G-005 point selection checks compound fill, dash gaps, clips and explicitly requested layer geometry',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(pathHitFixture);
  const observations=[];
  for(const {x,y,operator} of targets){
    const reply=await ctx.query(id,'objects',{page:1,point:[x,y]});
    // This fixture paints a white rectangle under each foreground shape.
    assert.equal(reply.items.length,operator?2:1);
    const background=reply.items.at(-1).item.source;
    assert.deepEqual([background.streamObjectNumber,background.operatorIndex],[4,2]);
    if(operator){
      const source=reply.items[0].item.source;
      const draw=await ctx.query(id,'node',{nodeId:source.nodeId});
      assert.equal(draw.node.operator,operator);
      assert.ok(source.paintOrder>background.paintOrder);
    }
    observations.push({x,y,operator,reply});
  }
  for(const invalid of [{},{page:1,lastPage:1},{page:1,rect:[0,0,1,1]},{page:1,intent:'text'}])
    await assert.rejects(ctx.query(id,'objects',{point:[12,12],...invalid}),/单页|点坐标/u);
  assert.deepEqual(readFileSync(path),sample(pathHitFixture));
  const layer=await ctx.open(layers);
  const groups=(await ctx.query(layer.id,'layers')).items;
  const hidden=groups.find(g=>g.name==='Green phase'),shown=groups.find(g=>g.name==='Red phase');
  const selector={page:2,point:[291,166]};
  const normal=await ctx.query(layer.id,'objects',selector);
  assert.equal(normal.items.length,0);
  const all=await ctx.query(layer.id,'objects',{...selector,layerMode:'all'});
  assert.equal(all.items.length,1);
  assert.equal(all.items[0].layerProjection.visible,false);
  assert.equal(all.items[0].layerProjection.reason,'optional-content');
  assert.equal(all.items[0].readOnly,true);
  const temporary=await ctx.query(layer.id,'objects',{...selector,layerVisibility:{[hidden.id]:true,[shown.id]:false}});
  assert.equal(temporary.items[0].layerProjection.visible,true);
  assert.equal(temporary.items[0].layerProjection.visibleByDefault,false);
  assert.deepEqual((await ctx.query(layer.id,'objects',selector)).items,[]);
  assert.deepEqual(readFileSync(layer.path),sample(layers));
  const rotated=await ctx.open(clipped);
  const measure=point=>ctx.query(rotated.id,'objects',{page:2,point,space:'user'});
  const discarded=await measure([150,480]),inside=await measure([410,480]);
  assert.deepEqual(discarded.coverage[0].point,[432,438]);
  assert.deepEqual(inside.coverage[0].point,[432,178]);
  assert.equal(discarded.items.length,0);
  assert.equal(inside.items.length,1);
  assert.equal(inside.items[0].definitionHandle.nodeId,'pdf:object:19:0');
  assert.deepEqual((await ctx.query(rotated.id,'objects',{page:2,point:[432,178]})).items,inside.items);
  assert.deepEqual(readFileSync(rotated.path),sample(clipped));
  save('shapes',{sources:[pathHitFixture,layers,clipped].map(name=>[name,sha(sample(name))]),
    observations,normal,all,temporary,discarded,inside});
}));

test('PDF-K-G-005 two glyphs clip by union until Q, including counters, and diagonal stroke gaps stay unselected',()=>setup(async ctx=>{
  const bytes=letterClip(),file=join(ctx.project,'clip.pdf'),ast=parse(bytes);
  writeFileSync(file,bytes);
  const {id}=await ctx.send('document.open',{path:file,editor:true});
  const rows=read(ast,{scope:'text',page:1},{environmentBonds}).items;
  assert.deepEqual(rows.map(t=>[t.text,t.renderingMode]),[['O',7],['O',7]]);
  const original=await ctx.send('document.status',{id});
  const rendered=await raster('clip.pdf',ast,1,1);
  const poppler=join(out,'clip-poppler');
  execFileSync('pdftoppm',['-png','-r','72','-singlefile',file,poppler]);
  writeFileSync(join(out,'clip.pdf'),bytes);
  writeFileSync(join(out,'clip.png'),rendered);
  async function reader(input) {
    const image=await loadImage(input);
    const ctx=createCanvas(image.width,image.height).getContext('2d');
    ctx.fillStyle='#fff';
    ctx.fillRect(0,0,image.width,image.height);
    ctx.drawImage(image,0,0);
    return (x,y)=>[...ctx.getImageData(x,image.height-y-1,1,1).data].slice(0,3);
  }
  const native=await reader(rendered),independent=await reader(poppler+'.png');
  const red=[255,0,0],blue=[0,0,255],white=[255,255,255];
  const checks=[];
  for (const [x,y,color] of [[55,140,red],[84,140,white],[109,140,red],[148,140,white],
    [195,140,red],[222,140,white],[249,140,red],[106,280,blue],[106,235,white],[40,284,white]]) {
    const point=[x+.5,y+.5];
    const response=await ctx.query(id,'objects',{page:1,point});
    const actual=native(x,y),reference=independent(x,y);
    for(const rgb of [actual,reference])
      assert.ok(rgb.every((v,c)=>Math.abs(v-color[c])<=3),JSON.stringify({x,y,color,actual,reference}));
    assert.equal(response.items.length,color===white?0:1);
    if(color!==white) {
      const {item}=response.items[0];
      assert.equal(item.clips.length,color===red?1:0);
      if(color===red)assert.equal(item.clips[0].rule,'nonzero');
      if(color===blue)assert.equal(item.stroke.width,6);
    }
    checks.push({point,color,actual,reference,occurrences:response.items.map(r=>r.occurrenceId)});
  }
  assert.deepEqual(await ctx.send('document.status',{id}),original);
  assert.deepEqual(readFileSync(file),bytes);
  save('glyphs',{source:sha(bytes),template:sha(sample(atlas)),checks,rows});
}));

test('PDF-K-N-001 the caller must approve every instance of the definition, and must have edit permission',()=>setup(async ctx=>{
  const opened=await ctx.open(nested),prior=sample(nested);
  const icon=createCanvas(14,22),paint=icon.getContext('2d');
  paint.fillStyle='#0000ff';
  paint.fillRect(0,0,14,22);
  async function inspect(id) {
    const q=await ctx.query(id,'objects',{page:1,lastPage:2,editHints:true});
    const images=q.items.filter(row=>row.type==='image');
    const uses=images.filter(row=>row.item.definition.objectNumber===7);
    const edit={operation:'replaceImageDefinition',documentId:q.documentId,revision:q.revision,
      ...uses[0].item.definition,expectedInstances:uses.map(row=>row.item.instanceKey),
      mimeType:'image/png',dataBase64:icon.toBuffer('image/png').toString('base64')};
    return {edit,uses,widths:images.map(row=>row.item.width),status:await ctx.send('document.status',{id})};
  }
  const path=join(ctx.project,'copy-only.pdf');
  await ctx.send('document.pdfProtect',{id:opened.id,path,method:'password',permissions:['copy'],encryptMetadata:true,
    userPassword:'read-test-only',ownerPassword:'owner-test-only',revision:(await ctx.send('document.status',{id:opened.id})).revision});
  const bytes=readFileSync(path);
  const {id}=await ctx.send('document.open',{path,editor:true,password:'read-test-only'});
  const restricted=await inspect(id),blocked=[];
  assert.equal(restricted.uses.length,3);
  assert.ok(restricted.uses.every(row=>row.readOnly && row.editing.actions.length===0));
  for(const [name,apply] of [['desktop',args=>ctx.send('document.pdfEdit',args)],['agent',args=>ctx.tool('document_edit',args)]]){
    await assert.rejects(apply({id,edit:restricted.edit,revision:restricted.status.revision}),error=>{
      blocked.push({name,reason:error.message});
      return /权限|不允许|未授权|只读|编辑|保护|限制|permission|protected|encrypted|read.only/iu.test(error.message);
    });
    assert.deepEqual(await ctx.send('document.status',{id}),restricted.status);
    assert.deepEqual(readFileSync(path),bytes);
  }
  const allowed=await inspect(opened.id),edit=allowed.edit;
  const submit=body=>ctx.tool('document_edit',{id:opened.id,revision:allowed.status.revision,edit:body});
  assert.deepEqual(allowed.widths,[800,800,800,800]);
  await assert.rejects(submit({...edit,expectedInstances:edit.expectedInstances.slice(1)}),/实例|不完整/u);
  assert.deepEqual(await ctx.send('document.status',{id:opened.id}),allowed.status);
  await submit(edit);
  const changed=await inspect(opened.id);
  assert.deepEqual(changed.widths,[14,14,800,14]);
  await ctx.send('document.command',{id:opened.id,direction:'undo'});
  assert.deepEqual((await inspect(opened.id)).widths,allowed.widths);
  await ctx.send('document.command',{id:opened.id,direction:'redo'});
  assert.deepEqual((await inspect(opened.id)).widths,changed.widths);
  assert.deepEqual(readFileSync(opened.path),prior);
  await ctx.send('document.save',{id:opened.id});
  await ctx.send('document.discard',{id:opened.id});
  const reopened=await inspect((await ctx.send('document.open',{path:opened.path,editor:true})).id);
  assert.deepEqual(reopened.widths,changed.widths);
  const updated=readFileSync(opened.path);
  assert.deepEqual(updated.subarray(0,prior.length),prior);
  writeFileSync(join(out,'definition.pdf'),updated);
  save('guard',{source:sha(prior),encrypted:sha(bytes),saved:sha(updated),blocked,
    instances:edit.expectedInstances,prior:allowed.widths,updated:changed.widths,reopened:reopened.widths});
}));
