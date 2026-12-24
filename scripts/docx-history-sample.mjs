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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { crc32 } from 'node:zlib';
import { unzipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export const name='docx-14-embedded-font-and-paragraph-flow.docx',donor='docx-23-valve-marker-pictures.docx';
export function historySample(samples){
  const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
  const source=readFileSync(join(samples,name)),media=readFileSync(join(samples,donor));
  const original=Buffer.from(unzipSync(media)['word/media/image1.png']);
  const int=n=>{const b=Buffer.alloc(4);b.writeUInt32BE(n);return b};
  function picture(n){
    const chunk=Buffer.concat([Buffer.from('tEXtVersion\0'),Buffer.alloc(16*1024,65+n)]);
    return Buffer.concat([original.subarray(0,-12),int(chunk.length-4),chunk,int(crc32(chunk)),original.subarray(-12)]);
  }
  const images=Array.from({length:10},(_,n)=>picture(n));
  const initial=open(name,source);
  const file=n=>'round-'+n+'.png';
  const mediaArgs=n=>({fileName:file(n),mimeType:'image/png',base64:images[n].toString('base64')});
  initial.apply({kind:'word.insertImage',paragraphId:initial.ast().word.blocks[1].id,offset:0,width:54,height:36,...mediaArgs(0)});
  const values=n=>[10+n,20+n,30+n];
  initial.apply({kind:'word.insertChart',title:'Gauge history',chartType:'pie',series:[
    {name:'Total',categories:['Intake','Check','Return'],values:values(0)},
  ]});
  const prepared=initial.save();
  initial.close();
  const seed=open(name,prepared);
  const target=s=>s.ast().word.blocks.find(b=>b.text==='Gauge verification');
  const drawings=s=>s.ast().word.blocks.flatMap(b=>(b.runs??[]).map(r=>r.image).filter(Boolean));
  const chart=s=>drawings(s).find(r=>r.chart);
  const image=s=>drawings(s).find(r=>!r.chart&&r.resourceId);
  const font=s=>s.ast().word.fonts.find(f=>f.embeddings.length===4);
  const series=s=>chart(s).chart.plots[0].series[0];
  const workbook=chart(seed).chart.workbook.partPath;
  const fontName=font(seed).name,photoId=image(seed).drawingId,chartId=chart(seed).drawingId;
  const sizes=images[0].length;
  const fontMap=s=>font(s).embeddings.map(entry=>{
    const bytes=s.readPreviewResource(entry.resourceId).bytes;
    return {id:entry.resourceId,style:entry.style,raw:sha(s.readPart(entry.partPath)),decoded:sha(bytes)};
  });
  const fonts=fontMap(seed);
  assert.equal(new Set(fonts.map(f=>f.decoded)).size,4);
  const paragraphId=target(seed).id;
  seed.close();
  const change=n=>({kind:'document.batch',commands:[
    {kind:'word.replaceImage',drawingId:photoId,...mediaArgs(n)},
    {kind:'word.updateChart',drawingId:chartId,embeddedSeries:{plotIndex:0,seriesIndex:0,values:values(n)}},
    {kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:5,
      format:{asciiFont:fontName,bold:!!(n&1),italic:!!(n&2)}},
  ]});
  return {sha,source,media,original,images,file,mediaArgs,values,prepared,target,drawings,chart,image,series,
    workbook,fontName,photoId,chartId,sizes,fontMap,fonts,change,paragraphId};
}
