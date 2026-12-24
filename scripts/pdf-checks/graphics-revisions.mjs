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
import { installed, treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { canvas } from './support/raster.mjs';
const {createCanvas,DOMMatrix,Image} = canvas;
import { out, sample, sha, save, engine, read, parse, compile } from './support/runtime.mjs';
const {renderPdfPageToCanvas} = await installed('document/dist/canvas/pdfCanvasDevice.js');

const {createPdfPreviewDocumentSourceFromAst}=await engine('pdfEngine');
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const build=sha(readFileSync(treeLock));
async function inspect(name,key,run){
  const bytes=sample(name),original=sha(bytes),ast=parse(bytes);
  const get=selector=>read(ast,selector,{readOnly:true});
  const source=createPdfPreviewDocumentSourceFromAst(name,ast);
  const images=[];
  async function render(number,scale=1){
    const preview=await source.createPreviewSnapshot(undefined,{pageOffset:number-1,pageLimit:1});
    const page=preview.pages[0];
    assert.deepEqual(preview.astRevision,{documentId:ast.documentId,revision:ast.revision});
    assert.ok(page.astSelection?.nodeId);
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page,renderResources:preview.renderResources,scale,browserRuntime});
    const file=key+'-'+number+'-'+scale+'.png',png=canvas.toBuffer('image/png');
    writeFileSync(join(out,file),png);
    const pixels=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
    const probes=[];
    images.push({file,sha:sha(png),pixels:sha(pixels),width:canvas.width,height:canvas.height,scale,probes});
    function pixel(x,y,color,label){
      const i=4*((canvas.height-1-Math.floor(y*scale))*canvas.width+Math.floor(x*scale));
      const rgba=[...pixels.slice(i,i+4)];
      assert.deepEqual(rgba.length,4);
      assert.ok((color.length===4?color:[...color,255]).every((n,k)=>Math.abs(n-rgba[k])<=2),JSON.stringify({label,x,y,rgba,color}));
      probes.push({x,y,rgba,label});
    }
    return {page,pixels,pixel};
  }
  const details=await run(get,render,ast);
  assert.equal(ast.revision,0);assert.equal(sha(compile(ast)),original);assert.equal(sha(sample(name)),original);
  save(key,{build,name,original,images,...details});
  console.log('verified',key);
}
const unpainted=[0,0,0,0],red=[255,0,0],green=[0,255,0],blue=[31,87,171];
await inspect('arch07-input-62a98455f55e.pdf','winding',async(get,render)=>{
  const operations=get({scope:'content-stream',page:1,objectNumber:7,limit:100}).nodes;
  const fills=operations.filter(node=>['f','f*'].includes(node.operator));
  assert.deepEqual(fills.slice(0,2).map(n=>n.operator),['f*','f']);
  for(const scale of [1,2]){
    const {pixel}=await render(1,scale);
    for(const x of [49,50,83,84,115,145,146,179,180,209,210,243,244,275,305,306,339,340]){
      const paint=x>=50&&x<180&&(x<84||x>=146)||x>=210&&x<340;
      pixel(x+0.25,533,paint?blue:unpainted,'horizontal through both centers');
    }
    for(const y of [467,468,501,502,533,563,564,597,598]){
      pixel(115,y+0.25,y>=468&&y<598&&(y<502||y>=564)?blue:unpainted,'even-odd');
      pixel(275,y+0.25,y>=468&&y<598?blue:unpainted,'nonzero');
    }
  }
  return {fills};
});
await inspect('arch07-stack-9582002af542.pdf','stack',async(get,render,ast)=>{
  const {contents,dict}=ast.pages[0];
  const order=dict.entries.Contents.map(ref=>ref.objectNumber);
  assert.deepEqual(order,[7,5,6,4]);
  const streams=order.map(objectNumber=>get({scope:'content-stream',page:1,objectNumber,limit:100}));
  const paints=[];
  for(const [i,stream] of streams.entries()){
    const ref=order[i];
    assert.equal(stream.ref.objectNumber,ref);
    assert.equal(contents[i],ast.objectNodes.get(ref+' 0').value);
    const raw=contents[i].data.toString('latin1');
    let last=0;
    for(const node of stream.nodes){
      const {start,end}=node.sourceSpan;
      assert.ok(start>=last && end>start && end<=raw.length);
      assert.equal(raw.slice(start,end).trim().split(/\s+/u).at(-1),node.operator);
      assert.equal(node.nodeId,'pdf:content:'+ref+':0:0:op:'+node.index);
      assert.equal(node.handle.revision,0);
      last=end;
      if(node.operator==='f')paints.push({ref,index:node.index,start,end});
    }
  }
  assert.deepEqual(paints.map(p=>p.ref),[7,5,6,6,4]);
  const full=get({scope:'content-stream',page:2,objectNumber:9,limit:100});
  assert.deepEqual(streams.flatMap(s=>s.nodes.map(n=>n.operator)),full.nodes.map(n=>n.operator));
  for(const scale of [1,2]){
    const first=await render(1,scale),second=await render(2,scale);
    assert.equal(sha(first.pixels),sha(second.pixels));
    for(const {pixel} of [first,second]){
      pixel(10,10,green,'before outer save');
      pixel(21,10,red,'translated');
      pixel(114,10,red,'outer clip inside');
      pixel(115,10,unpainted,'outer clip outside');
      pixel(44,25,unpainted,'inner clip left');
      pixel(45,25,[0,0,255,128],'inner alpha');
      pixel(64,25,[0,0,255,128],'inner clip right');
      pixel(65,25,unpainted,'inner clip outside');
      pixel(21,40,red,'outer red and opaque again');
      pixel(114,40,red,'outer clip restored');
      pixel(115,40,unpainted,'outer clip retained');
      pixel(10,60,green,'initial transform and color');
      pixel(124,60,green,'initial clip');
      pixel(126,60,unpainted,'outside');
    }
  }
  return {streams,paints,order};
});
