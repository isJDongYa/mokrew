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
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { canvas } from './support/raster.mjs';
const {createCanvas,Image,DOMMatrix} = canvas;
import { environmentBonds } from './support/raster.mjs';
import { engine, out, parse, sample, save, sha } from './support/runtime.mjs';
const {renderPdfPageToCanvas} = await installed('document/dist/canvas/pdfCanvasDevice.js');

const {createPdfPreviewDocumentSourceFromAst:open}=await engine('pdfEngine');
const report=[];
for(const [name,expected] of [['arch07-R417-6664a25f.pdf',22],['pdf-76-print-marks-and-tagged-destinations.pdf',17]]){
  const ast=parse(sample(name)),view=open(name,ast,{environmentBonds});
  const glyphs=[],runs=[];
  for(const [usage,scale,printBox]of [['View',1],['View',2],['Print',3,'mediaBox'],['Print',2,'artBox'],['View',1]]){
    const render=source=>source.createPreviewSnapshot(()=>'',{pageOffset:0,pageLimit:1,printBox,layers:{usage}},
      source===view?glyphs.length:0);
    const {pages:[page],renderResources:delta}=await render(view);
    const repeated=glyphs.length>0;
    assert.equal(delta.glyphOffset,glyphs.length);
    assert.equal(delta.glyphPaths.length,repeated?0:expected);
    glyphs.push(...delta.glyphPaths);
    assert.equal(delta.glyphVersion,glyphs.length);
    assert.equal(page.colorTarget.usage,usage);
    assert.equal(page.images.length,0);
    if(name.startsWith('pdf-76'))assert.equal(page.annotations.length,usage==='View'?4:1);
    const full=await render(open(name,ast,{environmentBonds}));
    assert.equal(full.renderResources.glyphPaths.length,expected);
    const state=view.glyphResources.snapshot();
    assert.ok(state.glyphPaths.every((path,index)=>path===glyphs[index]));
    const paint=async(paper,resources)=>{
      const canvas=createCanvas(1,1);
      await renderPdfPageToCanvas({page:paper,canvas,renderResources:resources,scale,
        browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}}});
      return canvas.toBuffer('image/png');
    };
    const bytes=await paint(page,{...delta,glyphOffset:0,glyphPaths:glyphs});
    const reference=await paint(full.pages[0],full.renderResources);
    assert.equal(sha(bytes),sha(reference));
    const file=name.slice(0,7)+'-'+runs.length+'.png';
    writeFileSync(join(out,file),bytes,{flag:'wx'});
    runs.push({usage,scale,printBox,page:[page.width,page.height],pixels:[bytes.readUInt32BE(16),bytes.readUInt32BE(20)],
      annotations:page.annotations.length,offset:delta.glyphOffset,delivered:delta.glyphPaths.length,version:delta.glyphVersion,
      retainedObjects:repeated?glyphs.length:0,sha:sha(bytes),cold:sha(reference),file});
  }
  assert.equal(runs[0].sha,runs.at(-1).sha);
  report.push({name,sha:sha(sample(name)),runs});
}
save('resources',report);
