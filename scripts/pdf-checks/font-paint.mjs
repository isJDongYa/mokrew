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
import { installed } from '../document-check.mjs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import { engine, out, parse, read, sample, save, setup, sha } from './support/runtime.mjs';
import {canvas as installedCanvas,environmentBonds,raster} from './support/raster.mjs';
const {createCanvas,loadImage}=installedCanvas;
const {applyPdfDocumentAstMutation,compilePdfDocumentAst}=await engine('document/pdfDocumentAst');
const { pdfDict, pdfRef, pdfName, maxPdfObjectNumber } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const type3='pdf-40-native-text-clipping-and-type3-atlas.pdf';
const stream=(content,entries={})=>({kind:'stream',dict:pdfDict(entries),data:Buffer.from(content,'latin1')});
function customType3() {
 const source=parse(sample(type3)),page=source.model.getPageTree().pages[0];
 const font=source.model.resolve(pdfRef(10));
 const start=maxPdfObjectNumber(source.model)+1,ref=i=>pdfRef(start+i);
 const ink=color=>stream(color+' rg 100 100 450 500 re f',{Type:pdfName('XObject'),Subtype:pdfName('Form'),BBox:[0,0,600,660],Resources:pdfDict({})});
 const local=pdfDict({XObject:pdfDict({Ink:ref(1)})});
 const inherited=pdfDict({...page.resources.entries,XObject:pdfDict({Ink:ref(0)})});
 const body='q 0 0 1 rg BT /Stencil 100 Tf 1 0 0 1 40 100 Tm (AB) Tj ET 240 130 25 25 re f Q\n';
 const objects=[
  {ref:ref(0),value:ink('0 1 0')},{ref:ref(1),value:ink('1 0 0')},
  {ref:pdfRef(10),value:pdfDict({...font.entries,FontMatrix:[.0015,0,0,.001,0,0],Resources:local})},
  {ref:pdfRef(11),value:stream('600 0 d0 /Ink Do')},
  {ref:page.pageRef,value:pdfDict({...page.dict.entries,Resources:inherited})},
  {ref:page.dict.entries.Contents,value:stream(body)},
 ];
 return compilePdfDocumentAst(applyPdfDocumentAstMutation(source,{objects}));
}
function subset() {
 const source=parse(sample('pdf-62-native-font-substitution-and-skew.pdf'));
 const donor=parse(sample('pdf-60-native-cid-vertical-and-cff-fonts.pdf'));
 const get=n=>donor.model.resolve(pdfRef(n));
 const start=maxPdfObjectNumber(source.model)+1,ref=i=>pdfRef(start+i);
 const {ToUnicode,...font}=get(6).entries;
 const contents=source.model.resolve(pdfRef(4));
 const data=Buffer.from(contents.data.toString('latin1').replace('(MISSING FONT)','<4181018102>'),'latin1');
 const objects=[
   {ref:pdfRef(4),value:{...contents,data}},
   {ref:pdfRef(5),value:pdfDict({...font,Encoding:ref(0),DescendantFonts:[ref(1)]})},
   {ref:ref(0),value:get(8)},
   {ref:ref(1),value:pdfDict({...get(10).entries,FontDescriptor:ref(2),CIDToGIDMap:ref(3)})},
   {ref:ref(2),value:pdfDict({...get(11).entries,FontFile2:ref(4)})},
   {ref:ref(3),value:get(12)},
   {ref:ref(4),value:get(13)},
 ];
 return compilePdfDocumentAst(applyPdfDocumentAstMutation(source,{objects}));
}
async function page(file,ast,scale=1) {
  const own=await raster(file,ast,1,scale),reference=execFileSync('pdftoppm',['-png','-r',String(scale*72),'-singlefile',file]);
  const planes=[];
  for(const [backend,data] of [['native',own],['poppler',reference]]){
    writeFileSync(file.replace(/\.pdf$/u,'-'+backend+(scale>1?'-'+scale+'x':'')+'.png'),data);
    const image=await loadImage(data),canvas=createCanvas(image.width,image.height),ctx=canvas.getContext('2d');
    ctx.fillStyle='#fff';
    ctx.fillRect(0,0,image.width,image.height);
    ctx.drawImage(image,0,0);
    const rgb=(x,y)=>[...ctx.getImageData(x,image.height-y-1,1,1).data].slice(0,3);
    const samples=(row,from,to,predicate)=>{
      const result=[];
      for(let x=from;x<=to;x++)if(predicate(...rgb(x,row)))result.push(x);
      return result;
    };
    const bounds=()=>{
      const bytes=ctx.getImageData(0,0,image.width,image.height).data,boxes=[];
      for(let x=0;x<image.width;x++){
        let bottom=image.height,top=-1;
        for(let y=0;y<image.height;y++) {
          if(bytes[((image.height-y-1)*image.width+x)*4]>=128)continue;
          bottom=Math.min(bottom,y);
          top=y;
        }
        if(top<bottom)continue;
        const prev=boxes.at(-1);
        if(!prev || prev[2]!==x)boxes.push([x,bottom,x+1,top+1]);
        else{
          prev[1]=Math.min(prev[1],bottom);
          prev[2]=x+1;
          prev[3]=Math.max(prev[3],top+1);
        }
      }
      return boxes.map(box=>box.map(x=>x/scale));
    };
    planes.push({backend,digest:sha(data),rgb,samples,bounds});
  }
  return planes;
}
async function transaction(ctx,name,bytes,inspect) {
  const file=join(ctx.project,name+'.pdf');
  writeFileSync(file,bytes);
  const {id}=await ctx.send('document.open',{path:file,editor:true});
  await ctx.send('document.mode',{id,edit:true});
  const load=async document=>{
    const response=await ctx.query(document,'text',{page:1,glyphDetails:true,order:'drawing'});
    assert.deepEqual(response.unreadable,[]);
    return response.items;
  };
  const begin=await load(id);
  const before=await ctx.send('document.status',{id});
  await inspect?.(id,begin,before);
  assert.deepEqual(await ctx.send('document.status',{id}),before);
  await ctx.tool('document_edit',{id,revision:before.revision,edit:{operation:'setMetadata',values:{Title:name}}});
  for(const direction of ['undo','redo'])await ctx.send('document.command',{id,direction});
  assert.deepEqual(readFileSync(file),bytes);
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const updated=readFileSync(file);
  assert.deepEqual(updated.subarray(0,bytes.length),bytes);
  const after=await load((await ctx.send('document.open',{path:file,editor:true})).id);
  const values=rows=>rows.map(row=>[row.text,row.width,row.glyphs,row.sourceCodes,row.reason,row.textPaint]);
  assert.deepEqual(values(after),values(begin));
  const pdf=join(out,name+'.pdf');
  writeFileSync(pdf,updated);
  const ast=parse(updated,{strictPageTree:true,repairPageTree:false});
  const planes=await page(pdf,ast);
  assert.equal(planes[0].digest,sha(await raster(name+'.pdf',parse(bytes),1,1)));
  return {planes,ast,report:{original:sha(bytes),updated:sha(updated),begin,after}};
}

test('PDF-S03-016 scaled Type 3 advances and private Form resources do not leak into the next glyph or path',()=>setup(async ctx=>{
  const data=customType3(),{planes,report}=await transaction(ctx,'type3-resource',data);
  const [row]=report.begin;
  assert.equal(row.text,'AB');
  assert.equal(row.width,186);
  assert.deepEqual(row.glyphs.map(g=>[g.baseline,g.endPoint]),[[[40,100],[130,100]],[[130,100],[226,100]]]);
  for(const plane of planes){
    const red=plane.samples(140,20,270,(r,g,b)=>r>230 && b<100 && g<100);
    const blue=plane.samples(140,20,227,(r,g,b)=>r<100 && g<100 && b>230);
    assert.equal(red[0],55);
    assert.ok(Math.abs(red.at(-1)-122)<=1);
    assert.deepEqual([blue[0],blue.at(-1)],[145,209]);
    assert.deepEqual(plane.rgb(133,140),[255,255,255]);
    assert.deepEqual(plane.rgb(253,140),[0,0,255]);
    plane.probes={red:[red[0],red.at(-1)],blue:[blue[0],blue.at(-1)],sentinel:plane.rgb(253,140)};
  }
  save('type3',{source:sha(sample(type3)),...report,planes});
}));

test('PDF-S03-017 missing ToUnicode in a CID subset keeps the embedded shapes and prohibits guessed replacement',()=>setup(async ctx=>{
  const data=subset();
  const {planes,report}=await transaction(ctx,'no-map',data,async(id,rows,state)=>{
    const [row,control]=rows;
    assert.equal(row.text,'���');
    assert.equal(row.glyphOutlineStatus,'rendered');
    assert.equal(row.reason,'unmapped');
    assert.equal(row.editTarget,undefined);
    assert.deepEqual(row.sourceCodes.map(c=>[c.cid,c.gid,c.unicodeMapped,c.mapping]),[
      [100,3,false,'unmapped'],[101,2,false,'unmapped'],[102,3,false,'unmapped']]);
    assert.ok(row.sourceCodes.every(c=>c.outlineSource==='embedded-truetype'));
    const target={...control.editTarget,nodeId:row.astSelection.nodeId,operatorIndex:row.contentSource.operatorIndex};
    await assert.rejects(ctx.tool('document_edit',{id,revision:state.revision,edit:{
      operation:'replaceText',pageNumber:1,target,text:'ABC'}}),/映射|替换|目标|unmapped|支持|编辑|encode/iu);
  });
  for(const plane of planes){
    const bounds=[];
    for(const [x0,x1] of [[31,46],[47,64],[65,79]]){
      const ink=[];
      for(let y=176;y<201;y++)for(const x of plane.samples(y,x0,x1,(r,g,b)=>r+g+b<240))ink.push([x,y]);
      assert.ok(ink.length>12);
      bounds.push([Math.min(...ink.map(p=>p[0])),Math.min(...ink.map(p=>p[1])),Math.max(...ink.map(p=>p[0])),Math.max(...ink.map(p=>p[1]))]);
    }
    plane.glyphs=bounds;
  }
  for(const [i,box] of planes[0].glyphs.entries())assert.ok(box.every((value,j)=>Math.abs(value-planes[1].glyphs[i][j])<=1));
  save('no-map',{sources:['pdf-62-native-font-substitution-and-skew.pdf','pdf-60-native-cid-vertical-and-cff-fonts.pdf'].map(s=>[s,sha(sample(s))]),
    ...report,planes});
}));

const transform65='pdf-65-native-affine-glyph-hit.pdf';
function skewFont(){
 const ast=parse(sample(transform65)),page=ast.model.getPageTree().pages[0];
 const contents='q 0 g BT /Outline 48 Tf 14 Tc 80 Tz 7 Ts 1 .2 .12 1 44 125 Tm (AB) Tj 2 Ts 60 Tz 14 Tc (AB) Tj ET Q\n';
 return compilePdfDocumentAst(applyPdfDocumentAstMutation(ast,{objects:[{ref:page.dict.entries.Contents,value:stream(contents)}]}));
}
test('PDF-S03-019 scaled and raised glyphs keep affine bounds separate from advances',()=>setup(async ctx=>{
  const {pdfGlyphBounds}=await engine('geometry/pdfGlyphBounds');
  assert.deepEqual(pdfGlyphBounds([{points:[0,0,0,2,0,100,100,100,100,0,3]}]),[0,0,100,75]);
  const {ast,report}=await transaction(ctx,'affine',skewFont());
  const glyphs=report.begin.flatMap(run=>run.glyphs);
  assert.deepEqual(report.begin.map(run=>run.text),['AB','AB']);
  assert.equal(glyphs.length,4);
  const close=(n,m,tolerance=1e-8)=>assert.ok(Math.abs(n-m)<=tolerance,String(n)+' differs from '+m);
  const coords=(actual,expected)=>expected.forEach((n,i)=>close(actual[i],n));
  let cursor=0;
  for(const [i,g] of glyphs.entries()){
    const [rise,scale]=i<2?[7,.8]:[2,.6];
    const at=(offset,y)=>[44+cursor+offset+.12*y,125+.2*(cursor+offset)+y];
    const width=48*.6*scale,step=width+14*scale;
    coords(g.origin,at(0,rise));
    coords(g.baseline,at(0,rise));
    coords(g.emTop,at(0,rise+48));
    coords(g.endPoint,at(step,rise));
    coords(g.widthEnd,at(width,rise));
    close(g.nativeAdvance,step);
    close(g.advance,step);
    cursor+=step;
  }
  const planes=await page(join(out,'affine.pdf'),ast,3);
  for(const plane of planes){
    plane.measured=plane.bounds();
    assert.equal(plane.measured.length,glyphs.length);
    for(const [i,box] of plane.measured.entries())box.forEach((n,j)=>close(n,glyphs[i].outlineBounds[j],.5));
  }
  save('affine',{source:sha(sample(transform65)),...report,planes});
}));

const cases=[[0,1],[0,0],[3,1],[7,1],[4,0]];
function visibility40() {
  const source=parse(sample(type3)),page=source.model.getPageTree().pages[0];
  const opacity=n=>pdfDict({Type:pdfName('ExtGState'),ca:n,CA:n});
  const resources=pdfDict({...page.resources.entries,ExtGState:pdfDict({Invisible:opacity(0),Solid:opacity(1)})});
  const contents=[145,40].flatMap(y=>cases.map(([mode,alpha],i)=>{
    const x=20+i*96;
    return 'q /'+(alpha?'Solid':'Invisible')+' gs 0 g BT /Font 52 Tf '+mode+' Tr 1 0 0 1 '+x+' '+y+' Tm (A) Tj ET /Solid gs '
      +(y===40?'1 0 0 rg '+x+' '+y+' 49 52 re f ':'')+'Q\n';
  })).join('');
  const objects=[
    {ref:page.pageRef,value:pdfDict({...page.dict.entries,Resources:resources})},
    {ref:page.dict.entries.Contents,value:stream(contents)},
  ];
  return compilePdfDocumentAst(applyPdfDocumentAstMutation(source,{objects}));
}

test('PDF-S03-020 zero opacity, hidden text and clip-only glyphs remain independently inspectable',()=>setup(async ctx=>{
  const {planes,report}=await transaction(ctx,'visibility',visibility40());
  assert.equal(report.begin.length,10);
  for(const [i,row] of report.begin.entries()){
    const [mode,alpha]=cases[i%cases.length],clip=mode>=4,visible=mode===0 && alpha===1;
    assert.equal(row.text,'A');
    assert.equal(row.renderingMode,mode);
    assert.equal(row.paintsVisibleInk,visible);
    assert.equal(row.sourceType,visible?'native':'invisible');
    assert.deepEqual(row.textPaint,{fillAlpha:alpha,strokeAlpha:alpha,contributesToClip:clip});
    assert.equal(row.glyphs[0].outlineBounds.length,4);
    assert.equal(row.sourceCodes[0].gid,report.begin[0].sourceCodes[0].gid);
    if(!visible) {
      assert.equal(row.readOnly,true);
      assert.equal(row.reason,clip?'text-clip':'invisible');
      assert.equal(row.editTarget,undefined);
    }
  }
  for(const plane of planes){
    const widths=(y,predicate)=>cases.map((_,i)=>plane.samples(y,20+i*96,68+i*96,predicate).length);
    plane.upper=widths(158,(r,g,b)=>r<128 && g<128 && b<128);
    plane.lower=widths(53,(r,g,b)=>r>230 && g<128 && b<128);
    assert.deepEqual(plane.upper,[24,0,0,0,0]);
    assert.deepEqual(plane.lower,[49,49,49,24,24]);
  }
  save('visibility',{source:sha(sample(type3)),cases,...report,planes});
}));
