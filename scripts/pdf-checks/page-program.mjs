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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {installed} from '../document-check.mjs';
import {readFileSync,writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {deflateSync} from 'node:zlib';
import { engine, out, parse, read, sample, save, setup, sha } from './support/runtime.mjs';
import {canvas as installedCanvas,environmentBonds} from './support/raster.mjs';
const {createCanvas,Image,loadImage}=installedCanvas;

const atlas='pdf-39-native-graphics-operator-atlas.pdf',photos='pdf-42-native-image-filters-and-stencils.pdf';
const shared='pdf-84-shared-form-instance-resources.pdf';
const {readPdfDocumentBuffer,createPdfPreviewDocumentSource}=await engine('pdfEngine');
const {applyPdfDocumentAstMutation,compilePdfDocumentAst,readPdfAstContentStream}=await engine('document/pdfDocumentAst');
const { pdfDict, pdfName, pdfRef, maxPdfObjectNumber } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const {createPdf2DocumentSession}=await engine('editing/pdfDocumentSession');
const {renderPdfPageToCanvas}=await installed('document/dist/canvas/pdfCanvasDevice.js');
function inkCount(canvas) {
  const data=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
  let count=0;
  for(let i=0;i<data.length;i+=4)
    if(data[i+3]>0 && Math.min(data[i],data[i+1],data[i+2])<245)count++;
  assert.ok(count>0,'page should contain visible marks');
  return count;
}
const stream=(text,entries={})=>({kind:'stream',dict:pdfDict(entries),data:Buffer.from(text,'latin1')});
const strict=bytes=>parse(bytes,{strictPageTree:true,repairPageTree:false});

function fromParts(name,contents) {
  const base=strict(sample(name)),page=base.model.getPageTree().pages[0],at=maxPdfObjectNumber(base.model)+1;
  const streams=contents.map((text,i)=>({ref:pdfRef(at+i),value:stream(text)}));
  const value=pdfDict({...page.dict.entries,Contents:streams.map(s=>s.ref)});
  const candidate=applyPdfDocumentAstMutation(base,{objects:[...streams,{ref:page.pageRef,value}]});
  return {bytes:compilePdfDocumentAst(candidate),ids:streams.map(s=>s.ref.objectNumber)};
}
const summary=data=>({bytes:data.length,sha256:sha(data)});
async function verifyPage(label,bytes,points=[],referenceScale=1) {
  const path=join(out,label+'.pdf');
  writeFileSync(path,bytes);
  const disk=readFileSync(path),ast=strict(disk),model=ast.model;
  const page=model.getPageTree().pages[0];
  const snapshot=await readPdfDocumentBuffer(path,disk,{environmentBonds});
  const interpreted=snapshot.pages[0];
  assert.deepEqual(interpreted.diagnostics,[]);
  const source=createPdfPreviewDocumentSource(path,disk,{environmentBonds});
  const snap=await source.createPreviewSnapshot((_file,id)=>id);
  const shown=snap.pages[0],{width,height}=shown;
  for(const image of shown.images) {
    const resource=await source.readImageResourceBuffer(image.resourceId);
    image.imageUrl='data:'+resource.mimeType+';base64,'+resource.buffer.toString('base64');
  }
  const layer=createCanvas(width,height),canvas=createCanvas(width,height);
  await renderPdfPageToCanvas({canvas:layer,page:shown,renderResources:snap.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)},window:{Image}}});
  const paper=canvas.getContext('2d');
  paper.fillStyle='#fff';
  paper.fillRect(0,0,width,height);
  paper.drawImage(layer,0,0);
  const png=canvas.toBuffer('image/png');
  writeFileSync(join(out,label+'.png'),png);
  const reference=join(out,label+'-poppler');
  execFileSync('pdftoppm',['-r','72','-png','-singlefile',path,reference],{stdio:'pipe'});
  const bitmap=await loadImage(reference+'.png');
  assert.deepEqual([bitmap.width,bitmap.height],[width,height]);
  const target=createCanvas(width,height);
  target.getContext('2d').drawImage(bitmap,0,0);
  const rgb=(source,x,y)=>[...source.getContext('2d').getImageData(x,source.height-y-1,1,1).data].slice(0,3);
  let comparisonCanvas=target;
  if(referenceScale!==1) {
    const scaled=reference+'-'+referenceScale+'x';
    execFileSync('pdftoppm',['-r',String(72*referenceScale),'-png','-singlefile',path,scaled],{stdio:'pipe'});
    const image=await loadImage(scaled+'.png');
    assert.deepEqual([image.width,image.height],[width*referenceScale,height*referenceScale]);
    comparisonCanvas=createCanvas(image.width,image.height);
    comparisonCanvas.getContext('2d').drawImage(image,0,0);
  }
  const pixelCenter=x=>Math.floor((x+0.5)*referenceScale);
  const samples=[];
  for(const [x,y,expected,tolerance=2] of points){
    const actual=rgb(canvas,x,y),comparison=rgb(comparisonCanvas,pixelCenter(x),pixelCenter(y));
    for(const [backend,color] of [['native',actual],['independent',comparison]])
      assert.ok(color.every((v,c)=>Math.abs(v-expected[c])<=tolerance),label+' '+backend+' '+x+','+y+' '+color+' expected '+expected);
    samples.push({x,y,expected,actual,comparison,referenceScale,comparisonAt72:rgb(target,x,y)});
  }
  const operations=interpreted.operations.map(({operator,operands,sourceSpan,operandSources,scope})=>({
    operator,operands,sourceSpan,operandSources,scope,
  }));
  return {file:summary(disk),version:ast.source.effectiveVersion,page:page.pageRef,contents:page.dict.entries.Contents,
    operations,samples,ink:inkCount(canvas),render:sha(png),comparison:sha(readFileSync(reference+'.png'))};
}

function savedMetadata(label,bytes) {
  const session=createPdf2DocumentSession(label+'.pdf',bytes);
  try {
    assert.equal(session.apply({operation:'setMetadata',values:{Title:label}}).changed,true);
    const saved=Buffer.from(session.serialize());
    assert.deepEqual(saved.subarray(0,bytes.length),bytes);
    return saved;
  } finally {session.close()}
}
const RED=[255,0,0],GREEN=[0,255,0],BLUE=[0,0,255],WHITE=[255,255,255];

test('PDF-S03-001 two streams carry q, CTM, path and operands across physical AST boundaries',()=>setup(async ctx=>{
  const first='q 2 0 0 ',second='1 37 105 cm ',paint='1 0 0 rg 0 0 73 30 re f Q\n';
  const parts=[[first+second+paint],[first+second,paint],[first,second+paint],
    [first,'\n% intervening whitespace\n','1 37 ','105 cm '+paint]];
  const points=[[40,110,RED],[180,130,RED],[184,110,WHITE],[20,15,WHITE]];
  const reports=[];
  for(const [index,program] of parts.entries()){
    const {bytes,ids}=fromParts(atlas,program);
    const report=await verifyPage('sequence-'+index,bytes,points);
    assert.deepEqual(report.operations.find(e=>e.operator==='cm').operands,[2,0,0,1,37,105]);
    if(reports.length) {
      assert.equal(report.render,reports[0].render);
      assert.equal(report.comparison,reports[0].comparison);
    }
    reports.push(report);
    if(index!==2)continue;
    const path=join(ctx.project,'split.pdf');
    writeFileSync(path,bytes);
    const {id}=await ctx.send('document.open',{path,editor:true});
    await ctx.send('document.mode',{id,edit:true});
    const inspect=async document=>{
      const start=await ctx.query(document,'content-stream',{page:1,objectNumber:ids[0]});
      assert.equal(start.trailingOperandCount,3);
      const raw=await ctx.query(document,'content-stream',{objectNumber:ids[1]});
      assert.deepEqual(raw.nodes[0].operands,[1,37,105]);
      const scope={page:1,streamIndex:1,objectNumber:ids[1]};
      const rest=await ctx.query(document,'content-stream',scope);
      assert.deepEqual(rest.nodes[0].operands,[2,0,0,1,37,105]);
      assert.deepEqual(rest.nodes[0].operandSources.map(s=>[s.streamIndex,s.ref.objectNumber,s.count]),[[0,ids[0],3],[1,ids[1],3]]);
      assert.equal(rest.nodes[0].readOnly,true);
      assert.deepEqual(rest.diagnostics,[]);
      await assert.rejects(ctx.query(document,'content-stream',{...scope,streamIndex:0}),/不匹配/u);
      return rest;
    };
    const before=await inspect(id);
    await ctx.tool('document_edit',{id,revision:before.origin.revision,edit:{operation:'setMetadata',values:{Title:'Split matrix'}}});
    const after=await inspect(id);
    await ctx.send('document.command',{id,direction:'undo'});
    const undo=await inspect(id);
    await ctx.send('document.command',{id,direction:'redo'});
    const redo=await inspect(id);
    assert.deepEqual(readFileSync(path),bytes);
    await ctx.send('document.save',{id});
    await ctx.send('document.discard',{id});
    const saved=readFileSync(path);
    assert.deepEqual(saved.subarray(0,bytes.length),bytes);
    const opened=await ctx.send('document.open',{path,editor:true});
    const reopened=await inspect(opened.id);
    const view=await verifyPage('sequence-saved',saved,points);
    assert.equal(view.render,report.render);
    save('sequence-query',{view,versions:[before,after,undo,redo,reopened].map(v=>[v.documentId,v.revision,v.nodes[0].operandSources])});
  }
  const text=fromParts(atlas,['q BT /F1 14 Tf 84 87 Td (Pier) ','Tj ET Q\n']);
  const body=await verifyPage('sequence-text',text.bytes);
  const ast=strict(text.bytes),run=read(ast,{scope:'text',page:1,editHints:true}).items[0];
  assert.deepEqual([run.text,run.x,run.y],['Pier',84,87]);
  assert.equal(run.editTarget,undefined);
  const call=read(ast,{scope:'content-stream',page:1,objectNumber:text.ids[1]}).nodes[0];
  assert.equal(call.reason,'split-operands');
  assert.equal(call.editTarget,undefined);
  save('sequence',{template:sha(sample(atlas)),reports,body,call});
}));

function shadowed() {
  const ast=strict(sample(shared)),page=ast.model.getPageTree().pages[0];
  const at=maxPdfObjectNumber(ast.model)+1,ref=i=>pdfRef(at+i);
  const resources=pdfDict({...page.resources.entries,
    XObject:pdfDict({...page.resources.entries.XObject.entries,Badge:ref(0)}),
    ExtGState:pdfDict({Accent:ref(1)})});
  const matrix=[1,0,0,1,154,45];
  const override=stream('0 1 0 rg -25 -25 70 70 re f\n',{
    Type:pdfName('XObject'),Subtype:pdfName('Form'),BBox:[0,0,16,16],Resources:pdfDict({}),
  });
  const objects=[
    {ref:ref(0),value:override},
    {ref:ref(1),value:pdfDict({Type:pdfName('ExtGState'),ca:.125,CA:.125})},
    {ref:ref(2),value:stream('q '+matrix.join(' ')+' cm /Badge Do Q\n')},
    {ref:page.pageRef,value:pdfDict({...page.dict.entries,Resources:resources,Contents:[...page.dict.entries.Contents,ref(2)]})},
  ];
  return compilePdfDocumentAst(applyPdfDocumentAstMutation(ast,{objects}));
}

test('PDF-S03-002 a repeated form resolves its own resources for both calls and respects the caller after returning',async()=>{
  const bytes=shadowed();
  const panel=[184,54,31],badge=[38,61,191];
  const points=[[40,175,panel],[110,178,badge],[190,173,panel],[257,178,badge],[130,180,WHITE],
    [302,53,GREEN],[298,53,WHITE],[317,53,WHITE]];
  const results=[];
  for(const [name,data] of [['shadowed',bytes],['shadowed-saved',savedMetadata('shadowed',bytes)]]){
    const report=await verifyPage(name,data,points);
    const ast=strict(data),forms=read(ast,{scope:'objects',page:1}).items.filter(item=>item.type==='form');
    assert.equal(forms.length,5);
    assert.deepEqual(forms.slice(0,4).map(f=>f.rect),[[32,162,126,230],[105,170,121,186],[178,162,272,230],[251,170,267,186]]);
    assert.deepEqual(forms.map(f=>f.item.source.streamIndex),[0,0,2,2,3]);
    for(const i of [0,2]){
      const panel=forms[i].item.source,badge=forms[i+1].item.source;
      assert.deepEqual([panel.formObjectNumber,badge.formObjectNumber],[6,8]);
      assert.deepEqual(badge.formPath.calls.map(c=>c.streamIndex),[i]);
      const call=read(ast,{scope:'content-stream',page:1,objectNumber:4,streamIndex:i});
      assert.equal(call.streamIndex,i);
      assert.equal(call.nodes[2].operator,'Do');
    }
    assert.throws(()=>read(ast,{scope:'content-stream',page:1,objectNumber:4}),/唯一/u);
    assert.notEqual(forms[4].item.source.formObjectNumber,8);
    assert.deepEqual(forms[4].rect,[300,45,316,61]);
    results.push({report,forms:forms.map(f=>({id:f.occurrenceId,rect:f.rect,matrix:f.item.matrix,source:f.item.source}))});
  }
  assert.equal(results[0].report.render,results[1].report.render);
  save('shadowed',{template:sha(sample(shared)),results});
});

test('PDF-S03-003 nonzero and even-odd path clipping preserve holes, the clip edge and restoration',async()=>{
  const results=[];
  for(const rule of ['W','W*']){
    const parts=['q 30 30 100 100 re 50 50 60 60 re '+rule+' n\n','1 0 0 rg 0 0 200 200 re f Q 0 0 1 rg 155 40 15 15 re f\n'];
    const {bytes}=fromParts(atlas,parts),label=rule==='W'?'nonzero':'evenodd';
    const center=rule==='W'?RED:WHITE;
    const points=[[29,70,WHITE],[30,70,RED],[49,70,RED],[50,70,center],[79,79,center],[109,70,center],[110,70,RED],
      [129,70,RED],[130,70,WHITE],[160,49,BLUE]];
    // Compare exact pixel centers, and keep the antialiased 72 dpi transition pixels as evidence.
    const source=await verifyPage(label,bytes,points,3);
    const saved=await verifyPage(label+'-saved',savedMetadata(label,bytes),points,3);
    assert.equal(source.render,saved.render);
    const objects=read(strict(bytes),{scope:'objects',page:1}).items.filter(e=>e.type==='path');
    assert.equal(objects.length,2);
    assert.equal(objects[0].item.clips[0].rule,label);
    assert.equal(objects[1].item.clips.length,0);
    results.push({rule,source,saved,objects});
  }
  assert.notEqual(results[0].source.render,results[1].source.render);
  save('clip',{template:sha(sample(atlas)),results});
});

test('PDF-S03-004 a delimited EI within raw, flate and JPEG data cannot launch a new operator',async()=>{
  const pixels=Buffer.from([255,0,0,32,69,73,32,0,0,0,255,0]);
  const texture=createCanvas(4,1),context=texture.getContext('2d');
  context.fillStyle='#f00';
  context.fillRect(0,0,4,1);
  const encoded=texture.toBuffer('image/jpeg');
  const comment=Buffer.from([32,69,73,32,255,217,32,81,32]);
  const jpeg=Buffer.concat([encoded.subarray(0,2),Buffer.from([255,254,0,comment.length+2]),comment,encoded.subarray(2)]);
  const reports=[];
  for (const [label,filter,data] of [['raw','',pixels],['flate','/F /Fl',deflateSync(pixels,{level:0})],['dct','/F /DCTDecode',jpeg]]) {
    assert.ok(data.includes(Buffer.from(' EI ')));
    const head='q 160 0 0 40 28 44 cm BI /W 4 /H 1 /BPC 8 /CS /RGB '+filter+' ID\n';
    const content=head+data.toString('latin1')+'\nEI Q 0 0 1 rg 205 44 40 40 re f\n';
    const {bytes,ids}=fromParts(photos,[content]);
    const ast=strict(bytes),program=readPdfAstContentStream(ast,pdfRef(ids[0]));
    const inline=program.nodes[2].inlineImage;
    assert.equal(program.opaque,false);
    assert.deepEqual(inline.data,data);
    assert.deepEqual(program.nodes.map(op=>op.operator),['q','cm','BI','Q','rg','re','f']);
    const points=[[40,60,RED,4],[173,60,label==='dct'?RED:GREEN,4],[218,60,BLUE,2]];
    const original=await verifyPage('inline-'+label,bytes,points);
    const saved=await verifyPage('inline-'+label+'-saved',savedMetadata(label,bytes),points);
    assert.equal(original.render,saved.render);
    const broken=fromParts(photos,[head+data.toString('latin1')+'\nQ 0 0 1 rg 205 44 40 40 re f\n']);
    const damaged=read(strict(broken.bytes),{scope:'content-stream',objectNumber:broken.ids[0]});
    assert.equal(damaged.opaque,true);
    assert.equal(damaged.diagnostics[0].code,'pdf-content.incomplete-inline-image');
    assert.deepEqual(damaged.nodes.map(op=>op.operator),['q','cm','BI']);
    writeFileSync(join(out,'inline-'+label+'-missing-ei.pdf'),broken.bytes);
    reports.push({label,data:summary(data),spans:inline.spans,original,saved,damaged});
  }
  save('inline',{template:sha(sample(photos)),reports});
});

test('PDF-K-F-006 damaged streams report the owner while valid pages remain independently queryable and drawable',async()=>{
  const sampleName='pdf-core-mokrew-k053-boundaries-20261214-f47c.pdf',source=sample(sampleName),ast=strict(source);
  const preview=createPdfPreviewDocumentSource(sampleName,source,{environmentBonds});
  const load=page=>preview.createPreviewSnapshot(String,{pageOffset:page-1,pageLimit:1});
  const failed=[],drawn=[];
  for(const [page,objectNumber,next] of [[2,6,1],[3,8,4],[5,13,6]]){
    const part=read(ast,{scope:'content-stream',objectNumber,page});
    assert.ok(part.opaque && part.uninterpreted && part.diagnostics.length);
    await assert.rejects(load(page),error=>{
      assert.ok(error.message.startsWith(objectNumber+' 0 R'));
      failed.push({page,objectNumber,message:error.message,range:part.uninterpreted,diagnostics:part.diagnostics});
      return true;
    });
    const valid=read(ast,{scope:'text',page:next});
    const snapshot=await load(next),view=snapshot.pages[0];
    assert.ok(valid.items.length>0);
    assert.equal(valid.items[0].text,view.textItems[0].text);
    const canvas=createCanvas(view.width,view.height);
    await renderPdfPageToCanvas({canvas,page:view,renderResources:snapshot.renderResources,scale:1,
      browserRuntime:{document:{createElement:()=>createCanvas(1,1)},window:{Image}}});
    const png=canvas.toBuffer('image/png');
    writeFileSync(join(out,'good-'+next+'.png'),png);
    drawn.push({page:next,text:valid.items[0].text,ink:inkCount(canvas),preview:summary(png)});
  }
  const candidate=fromParts(atlas,['q BT /F1 17 Tf 72 92 Td\n','(CONTINUE) Tj ET Q\n']);
  const run=read(strict(candidate.bytes),{scope:'text',page:1}).items[0];
  assert.equal(run.text,'CONTINUE');
  const joined=fromParts(atlas,['q BT /F1 17 Tf 72 92 Td\n(CONTINUE) Tj ET Q\n']);
  const ref=await verifyPage('letter-joined',joined.bytes),check=await verifyPage('letter-split',candidate.bytes);
  assert.equal(check.render,ref.render);
  assert.equal(check.comparison,ref.comparison);
  save('isolation',{source:summary(source),failed,drawn,ref,check,run});
});
