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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {strFromU8,unzipSync} from 'fflate';
import {createCanvas} from '@napi-rs/canvas';
const { solvePptxTextFit } = await installed('pptx-shared/dist/pptx-text-fit.js');
const { createPptxDocumentSession } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { pageFonts } = await installed('growth.document.pptx/dist/engine/pptxRuntime/render/pageFonts.js');
const { measurePptxText,paintText } = await installed('growth.document.pptx/dist/engine/pptxRuntime/render/textLayout.js');

const [fixtures,dir]=process.argv.slice(2);
const input=join(fixtures,'arch07-input-b0d15b5a6861.pptx');
const output=resolve(dir);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
mkdirSync(output,{recursive:true});
test('discrete search visits a higher fitting island, detects exhaustion and never measures a repeated scale',()=>{
  const seen=new Set();
  const result=solvePptxTextFit(.4,scale=>{
    assert(!seen.has(scale));
    seen.add(scale);
    return scale;
  },s=>s<.4 || s>.79 && s<.83,true);
  assert.ok(result.scale>.82 && result.scale<.83);
  assert.ok(result.probes.length<=28);
  assert.equal(solvePptxTextFit(.5,x=>x,()=>false,true).exhausted,true);
  assert.equal(solvePptxTextFit(.5,x=>x,()=>true).scale,1);
});

test('P third-round box, non-painting measurements and actual drawing agree across edits and cold recompilation',()=>{
  const original=readFileSync(input);
  const doc=createPptxDocumentSession(input,original);
  const canvas=createCanvas(360,100);
  const ctx=canvas.getContext('2d');
  ctx.scale(1/12700,1/12700);
  const typefaces=pageFonts({ast:doc.ast()},new Map());
  const layout={typefaces,remaining:1000000,theme:{fonts:{}},frame:{toPage:[1,0,0,1,0,0]}};
  const frame={x:0,y:0,width:2926080,height:603504};
  const shape=(session,name='Shrink')=>session.ast().presentation.slides[0].elements.find(s=>s.name===name);
  const witness=[];
  const pixels=()=>sha(ctx.getImageData(0,0,360,100).data);
  const savedProperties=bytes=>{
    const slide=strFromU8(unzipSync(bytes)['ppt/slides/slide1.xml']);
    const start=slide.indexOf('name="Shrink"');
    assert.ok(start>0);
    const body=slide.slice(start,slide.indexOf('</p:sp>',start));
    const sizes=[...body.matchAll(/<a:rPr [^>]*sz="(\d+)"/gu)].map(item=>Number(item[1]));
    assert.ok(sizes.length && sizes.every(value=>value===2400));
    return {sizes,fit:body.match(/<a:normAutofit[^>]*>/u)?.[0]};
  };
  const geometry=layout=>({lineEnds:layout.lines.map(line=>line.end),
    boxes:layout.lines.map(line=>line.bounds),glyphs:layout.glyphs.length,
    sampleGlyph:layout.glyphs[0]?.polygon,fullyHidden:layout.glyphs.filter(item=>item.visible.length===0).length});
  const change=(length,count=1)=>{
    const paragraphs=Array.from({length:count},()=>({runs:[{text:'1234567890'.repeat(length).slice(0,length/count),fontSize:24,fontFamily:'Courier New'}]}));
    doc.apply({kind:'presentation.setShapeText',slideId:doc.ast().presentation.slides[0].id,shapeId:shape(doc).id,paragraphs});
    const state=doc.state(),ast=doc.ast();
    const before=JSON.stringify(shape(doc).textBody);
    const body=shape(doc).textBody;
    const visible=pixels(),budget=layout.remaining;
    const measured=measurePptxText(ctx,layout,frame,body);
    assert.deepEqual(measurePptxText(ctx,layout,frame,body),measured);
    assert.equal(visible,pixels());
    assert.equal(layout.remaining,budget);
    assert.equal(doc.ast(),ast);
    assert.deepEqual(doc.state(),state);
    assert.equal(JSON.stringify(shape(doc).textBody),before);
    const drawn=paintText(ctx,layout,frame,body);
    assert.deepEqual(drawn,measured);
    assert.equal(JSON.stringify(shape(doc).textBody),before);
    assert.equal(drawn.fonts[0].originalSize,24);
    const fixed=measurePptxText(ctx,layout,frame,{...body,properties:{...body.properties,overflow:'none',fontScale:50}});
    assert.equal(fixed.scale,1);
    const regrown=measurePptxText(ctx,layout,frame,{...body,properties:{...body.properties,fontScale:50}});
    if (length===8) assert.equal(regrown.scale,1);
    const compiled=doc.serialize();
    const properties=savedProperties(compiled);
    writeFileSync(join(output,'length-'+length+'.pptx'),compiled);
    witness.push({length,count,inputHash:sha(before),revision:state.revision,dirty:state.dirty,
      properties,geometry:geometry(measured),pixelsBefore:visible,sha256:sha(compiled),scale:drawn.scale,lines:drawn.lineCount,probes:drawn.fitProbes,overflow:drawn.overflow,
      exhausted:drawn.fitExhausted,original:drawn.fonts[0].originalSize,font:drawn.fonts[0].family,clipped:drawn.clippedRanges,
      fixed:{scale:fixed.scale,overflow:fixed.overflow,geometry:geometry(fixed)},baseline:drawn.lastBaseline});
  };
  try {
    const blank=pixels();
    for(const n of [16,17,40,41,80,8]) change(n);
    assert.notEqual(pixels(),blank);
    assert.equal(witness.at(-1).scale,1);
    assert.ok(witness[4].scale<1);
    change(320,4); change(1280,16);
    assert(doc.undo());assert(doc.redo());
    let bytes=doc.serialize();
    const files=[];
    for(let i=0;i<3;i++){
      const path=join(output,'reopen-'+i+'.pptx');
      writeFileSync(path,bytes);
      const reopened=createPptxDocumentSession(path,readFileSync(path));
      try {
        const box=shape(reopened);
        assert.equal(box.textBody.paragraphs.length,16);
        for(const p of box.textBody.paragraphs) assert.equal(p.runs[0].fontSize,24);
        const next=measurePptxText(ctx,layout,frame,box.textBody);
        assert.equal(next.scale,witness.at(-1).scale);
        assert.deepEqual(geometry(next),witness.at(-1).geometry);
        files.push({sha256:sha(bytes),scale:next.scale,lines:next.lineCount,geometry:geometry(next),properties:savedProperties(bytes)});
        bytes=reopened.serialize();
      } finally {reopened.close()}
    }
    writeFileSync(join(output,'fit.json'),JSON.stringify({source:sha(original),frame,witness,files},null,2));
  } finally { typefaces.close(); doc.close() }
});
