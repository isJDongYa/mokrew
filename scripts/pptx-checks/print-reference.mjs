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
// Reread the four native pages, the reviewed print proof and three chart
// generations. Keep page-level pixel differences separate from line breaks.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { buildId, documentCheck } from '../document-check.mjs';
import { sha256 as hash } from '../pptx-external-agent-roundtrip.mjs';
import { open } from './support/declaration-imports.mjs';

const directory = resolve(process.argv[2]);
const { output } = documentCheck('pptx','print-reference');
const read = name => readFileSync(join(directory,name));
const build = buildId();
const { application, hashes } = JSON.parse(read('record.json'));
assert.ok(application?.trim());
const input = read('Chinese.pptx');
const pdf = 'print.pdf';
const reference=hash(read(pdf));
// The print pages contain no searchable text. Pin the visual transcription
// to the actual reviewed PDF so another file cannot inherit this result.
assert.equal(reference,'785f75796daaf32bd150e49967d2dcecd92c8c06d8c19810ecd4b9ed9d777b62');
assert.equal(hash(input),'a2e426375ae9fd096ac1cdd1c07010f14c8903a74d84371f0dbab597d376057a');
const pages=[
  [['2','甲乙丙丁戊己庚）','甲乙丙丁戊己庚，','甲乙丙丁戊己庚辛'],
    ['3','编号','1234567890123456','甲乙丙丁戊己庚辛'],['4','甲乙丙丁','（温度）读','数，ＡＢ','Ｃ。'],
    ['5','甲乙丙丁','A\u00a0B复核'],['6','甲乙丙丁ABC','DEF验证'],['7','甲乙丙丁戊己，','校验']],
  [['2','Local image fill'],['3','Use the quadrants bitmap to fill the two shape contours'],
    ['10','Stretch image'],['11','Tile image'],['4'],['5']],
  [['2','Shape and image depth'],['3','Two native DrawingML 3D scenes, with flat controls underneath'],
    ['4'],['5'],['6'],['7']],
  [['2','Grouped extent mapping'],['3','The green child extends past its group baseline'],['5'],['6']],
];
const width=960,height=540;
function compareText(expected,lines,overflow){
  if (lines===undefined) return ['missing-object'];
  const errors=[];
  if (expected.join('')!==lines.join('')) errors.push('text-change');
  if (expected.length!==lines.length || expected.some((v,i)=>v.length!==lines[i]?.length)) errors.push('line-break');
  if (overflow && (overflow.x>0 || overflow.y>0)) errors.push('new-overflow');
  return errors;
}
assert.deepEqual(compareText(['甲'],undefined),['missing-object']);
assert.deepEqual(compareText(['甲'],['乙']),['text-change']);
assert.deepEqual(compareText(['甲'],['甲'],{x:1}),['new-overflow']);

async function raster(bytes,reference=false) {
  const image=await loadImage(bytes);
  const g=createCanvas(width,height).getContext('2d');
  // The External print panel fitted the 16:9 slide to a centered landscape A4
  // sheet. Remove the paper margin once, with no per-object registration.
  const h=image.width*height/width;
  if (reference) assert.ok(Math.abs(image.width/image.height - 842/595)<.002);
  else assert.equal(image.height,h);
  g.drawImage(image,0,(image.height-h)/2,image.width,h,0,0,width,height);
  return g;
}
function difference(a,b) {
  const diff=createCanvas(width,height).getContext('2d');
  const overlay=diff.createImageData(width,height);
  const p=a.getImageData(0,0,width,height).data, q=b.getImageData(0,0,width,height).data;
  for (let i=0;i<q.length;i+=4) {
    const delta=Math.max(...[0,1,2].map(k=>Math.abs(p[i+k]-q[i+k])));
    overlay.data.set([210,34,66,delta],i);
  }
  diff.putImageData(overlay,0,0);
  const region=(x=0,y=0,r=width,bottom=height)=>{
    let sum=0,count=0,visible=0,max=0;
    for (let j=Math.max(y,0);j<Math.min(bottom,height);j++) for(let k=Math.max(x,0);k<Math.min(width,r);k++){
      const d=overlay.data[4*(j*width+k)+3];
      sum+=d; count++; max=Math.max(max,d); if(d>=16)visible++;
    }
    return {count,mean:count?sum/count:null,max,deltaAtLeast16:visible};
  };
  return {diff,region};
}

const d=open('Chinese.pptx',input);
const report={build,application,input:hash(input),reference,transcription:'visual transcription of reviewed paper pages',
  fontWarning:true,pages:[]};
assert.equal(d.ast().presentation.slides.length,pages.length);
try {
  for (const [i,objects] of pages.entries()){
    const page=i+1, id=String(page);
    const prefix=join(output,'page-'+id);
    execFileSync('pdftoppm',['-singlefile','-f',id,'-l',id,'-r','144','-png',join(directory,pdf),prefix+'-paper']);
    const ref=await raster(readFileSync(prefix+'-paper.png'),true);
    const png=d.preview({view:'pptx-agent-page',selector:{page,width}});
    const actual=await raster(png.bytes);
    const {diff,region}=difference(ref,actual);
    const layout=d.preview({view:'pptx-agent-ast',selector:{scope:'layout',page,detail:true,limit:100}}).pptx;
    const frames=layout.drawings.items;
    const order=frames.map(f=>f.shapeId);
    const errors=[];
    if (JSON.stringify(order)!==JSON.stringify(objects.map(row=>row[0]))) errors.push('drawing-order-or-count');
    const items=objects.map(([shapeId,...expected])=>{
      const frame=frames.find(o=>o.shapeId===shapeId);
      if (!frame) return {shapeId,errors:['missing-object']};
      const shape=d.ast().presentation.slides[i].elements.flatMap(o=>o.children??[o]).find(o=>o.id===shapeId);
      const text=shape.textBody?.paragraphs.map(p=>p.text).join('\n') ?? '';
      const box=layout.boxes.items.find(b=>b.shapeId===shapeId);
      const lines=box?.lines.map(line=>text.slice(line.start,line.end)) ?? [];
      const x=frame.polygon.map(p=>p.x*width/layout.size.width), y=frame.polygon.map(p=>p.y*height/layout.size.height);
      const bounds=[Math.floor(Math.min(...x)),Math.floor(Math.min(...y)),Math.ceil(Math.max(...x)),Math.ceil(Math.max(...y))];
      return {shapeId,kind:frame.kind,layer:frame.layer,expected,lines,bounds,polygon:frame.polygon,overflow:box?.overflow,
        crop:shape.crop,fill:shape.fill?.color,fonts:box?.fonts.map(f=>({requested:f.requested,used:f.family})),
        errors:compareText(expected,lines,box?.overflow),difference:region(...bounds)};
    });
    for (const [name,ctx] of [['reference',ref],['mokrew',actual],['difference',diff]])
      writeFileSync(prefix+'-'+name+'.png',ctx.canvas.encodeSync('png'));
    report.pages.push({page,order,items,errors,backgroundHash:layout.backgroundHash,limitations:png.metadata.limitations,
      failures:png.metadata.failures,pixelDifference:region()});
  }
} finally { d.close(); }

const generations = ['source.pptx','saved.pptx','returned.pptx'].map((name,index) => {
  const bytes = read(name);
  assert.equal(hash(bytes), hashes[index]);
  const doc = open(name,bytes);
  try {
    const chart = doc.ast().presentation.slides[1].elements.find(e => e.type === 'chart');
    const values = chart.series.map(s => s.values);
    assert.deepEqual(values, [[137,83,index === 2 ? 65 : 50],[40,35,46]]);
    const cells = chart.workbookAst.sheets[0].cells;
    for (const [col,series] of values.entries()) {
      for (const [i,v] of series.entries()) assert.equal(cells['BC'[col]+(i+2)].value,v);
    }
    assert.equal(chart.editableData, true);
    return { name, sha256:hash(bytes), chart:chart.partPath, source:chart.sourceWorkbook.partPath, values };
  } finally { doc.close(); }
});
report.chart = {generations, externalDataEntry:'not-verified'};
writeFileSync(join(output,'reference.json'),JSON.stringify(report,null,2));
for(const page of report.pages) {
  assert.deepEqual(page.errors,[]);
  assert.deepEqual(page.failures,[]);
  for(const item of page.items)assert.deepEqual(item.errors,[],JSON.stringify(item));
  console.log('page',page.page,'objects',page.items.length,'pixels with channel difference >= 16',page.pixelDifference.deltaAtLeast16,page.limitations);
}
