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
import { buildId, installed } from './document-check.mjs';
// Draw the same authored noAutofit box through the real glyph painter with
// horizontal and vertical clipping enabled/disabled independently.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas} from '@napi-rs/canvas';
import {strFromU8,unzipSync} from 'fflate';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { pageFonts } = await installed('growth.document.pptx/dist/engine/pptxRuntime/render/pageFonts.js');
const { measurePptxText,paintText } = await installed('growth.document.pptx/dist/engine/pptxRuntime/render/textLayout.js');

const [fixtures,out]=process.argv.slice(2);
const input=join(fixtures,'arch07-input-b0d15b5a6861.pptx');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const original=readFileSync(input);
const report={source:sha(original),build:buildId(),cases:[]};
mkdirSync(out,{recursive:true});
const shape=s=>s.ast().presentation.slides[0].elements.find(s=>s.name==='Fixed');
const emu=12700;
const text='1234567890'.repeat(7);
function draw(session,frame,path) {
  const body=shape(session).textBody;
  assert.equal(body.properties.overflow,'none');
  assert.equal(body.paragraphs[0].runs[0].fontSize,24);
  const root=session.ast(),state=session.state();
  const typefaces=pageFonts({ast:root},new Map());
  try {
    const canvas=createCanvas(1152,218),ctx=canvas.getContext('2d');
    ctx.scale(1/emu,1/emu);
    const layout={typefaces,remaining:1000000,theme:{fonts:{}},frame:{toPage:[1,0,0,1,0,0]}};
    const measured=measurePptxText(ctx,layout,frame,body);
    const visible=paintText(ctx,layout,frame,body);
    assert.deepEqual(visible,measured);
    assert.equal(visible.scale,1);
    assert.equal(visible.expansion.amount,0);
    assert.equal(visible.fonts[0].originalSize,24);
    const {data}=ctx.getImageData(0,0,canvas.width,canvas.height);
    let inside=0,right=0,below=0;
    for(let i=3;i<data.length;i+=4){
      if(!data[i])continue;
      const x=(i>>2)%canvas.width,y=Math.floor((i>>2)/canvas.width);
      if(x>=Math.ceil(frame.width/emu))right++;
      else if(y>=Math.ceil(frame.height/emu))below++;
      else inside++;
    }
    assert.ok(inside>0);
    const image=canvas.toBuffer('image/png');
    if(path)writeFileSync(path,image);
    assert.equal(session.ast(),root);
    assert.deepEqual(session.state(),state);
    return {scale:visible.scale,lines:visible.lines.map(l=>l.end),overflow:visible.overflow,
      clipped:visible.clippedRanges,pixels:{inside,right,below},image:sha(image)};
  } finally {typefaces.close()}
}
for(const wrap of ['none','square'])for(const mode of ['clip','overflow']){
  const id=wrap+'-'+mode;
  const session=open(input,original);
  const initial=shape(session);
  const frame={...initial.bounds,x:0,y:0};
  const target={slideId:session.ast().presentation.slides[0].id,shapeId:initial.id};
  const properties={wrap,overflow:'none',horizontalOverflow:mode,verticalOverflow:mode};
  const commands=[
    {kind:'presentation.setShapeText',...target,paragraphs:[{runs:[{text,fontSize:24,fontFamily:'Courier New'}]}]},
    {kind:'presentation.setTextBoxProperties',...target,properties},
  ];
  session.apply({kind:'document.batch',commands});
  assert.equal(shape(session).text,text);
  assert.ok(session.undo());
  assert.equal(shape(session).text,initial.text);
  assert.ok(session.redo());
  assert.equal(shape(session).text,text);
  assert.deepEqual(shape(session).bounds,initial.bounds);
  const drawn=draw(session,frame,join(out,id+'.png'));
  if(wrap==='none'){
    assert.deepEqual(drawn.lines,[text.length]);
    assert.ok(drawn.overflow.x>0);
    assert.equal(drawn.overflow.y,0);
    assert.equal(drawn.pixels.right>0,mode==='overflow');
  } else {
    assert.ok(drawn.lines.length>1);
    assert.ok(drawn.overflow.y>0);
    assert.equal(drawn.pixels.below>0,mode==='overflow');
  }
  assert.equal(drawn.clipped.length>0,mode==='clip');
  const output=join(out,id+'.pptx');
  writeFileSync(output,session.serialize());
  session.close();
  const data=readFileSync(output);
  const xml=strFromU8(unzipSync(data)['ppt/slides/slide1.xml']);
  const pos=xml.indexOf('name="Fixed"');
  assert.ok(pos>0);
  const authored=xml.slice(pos,xml.indexOf('</p:sp>',pos));
  assert.match(authored,/<a:noAutofit\b/u);
  assert.match(authored,/<a:rPr [^>]*sz="2400"/u);
  const reopened=open(output,data);
  assert.deepEqual(shape(reopened).bounds,initial.bounds);
  assert.equal(shape(reopened).text,text);
  assert.deepEqual(draw(reopened,frame),drawn);
  reopened.close();
  report.cases.push({id,properties,bounds:initial.bounds,drawn,sha:sha(data)});
  console.log(id,drawn.lines,drawn.pixels);
}
assert.equal(sha(readFileSync(input)),report.source);
writeFileSync(join(out,'cases.json'),JSON.stringify(report,null,2)+'\n');
