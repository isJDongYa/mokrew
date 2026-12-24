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
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { probe, floatFixtures } from './check-docx-page-geometry-desktop.mjs';
import { renderedPages, collectDownloads } from './check-docx-theme-print-desktop.mjs';

export { floatFixtures };
export const unitFixtures=['docx-09-section-paper-settings.docx'];
export const checkFloatOutput=context=>checkOutput(context,floatFixtures[0]);

// Check the input units independently of the renderer's unit conversion.
function checkPhysicalUnits(file,{ast,geom},exportPages) {
  const parts=unzipSync(readFileSync(file));
  const xml=strFromU8(parts['word/document.xml']);
  const mirrored=/<w:mirrorMargins\b/u.test(strFromU8(parts['word/settings.xml']));
  const sections=Array.from(xml.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu),m=>m[0]);
  const extents=new Map(Array.from(xml.matchAll(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/gu),([anchor])=>{
    const [,cx,cy]=anchor.match(/<wp:extent cx="(\d+)" cy="(\d+)"/u);
    return [anchor.match(/<wp:docPr id="(\d+)"/u)[1],[Number(cx),Number(cy)]];
  }));
  const close=(a,b,tolerance=.00001)=>assert.ok(Math.abs(a-b)<tolerance,a+' vs '+b);
  assert.ok(sections.length===1||sections.length===ast.length);
  return ast.map(([label,paper,metrics],i)=>{
    const section=sections.length===1?sections[0]:sections[i];
    const attr=(tag,key)=>Number(section.match(new RegExp('<w:'+tag+' [^>]*w:'+key+'="([0-9]+)"'))[1]);
    const size=['w','h'].map(k=>attr('pgSz',k));
    const [left,right,gutter]=['left','right','gutter'].map(k=>attr('pgMar',k));
    const margins=[left,right];
    margins[Number(/<w:rtlGutter\b/u.test(section))]+=gutter;
    if(mirrored&&i%2)margins.reverse();
    assert.deepEqual([paper.width,paper.height],size.map(v=>v/15));
    assert.deepEqual([geom[i].width,geom[i].height],size.map(v=>v/15));
    assert.deepEqual(exportPages[i].size,size.map(v=>v/10)); // PDF at 2 pixels per point
    close(metrics.left,margins[0]/15);close(metrics.right,margins[1]/15);
    const objects=metrics.objects.map(({id,x,y,width,height})=>{
      const emu=extents.get(id);
      close(width,emu[0]/9525);close(height,emu[1]/9525);
      const box=geom[i].boxes.find(b=>b.kind!=='TD'&&Math.abs(b.left-x)<.1);
      assert.ok(box);
      close(box.right-box.left,width,.1);close(box.bottom,y+height,.1);
      return {id,emu,width,height};
    });
    return {label,sizeTwips:size,paper,mirrored,gutter,marginsTwips:margins,objects,pdfAt2x:exportPages[i].size};
  });
}

// Compare layout in physical CSS units. The desktop is launched twice, once
// visibly and once with --headless. Both use the same printToPDF service.
function coordinates() {
  return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),page=>{
    const box=page.getBoundingClientRect(),width=parseFloat(page.style.inlineSize),scale=box.width/width;
    const x=value=>(value-box.x)/scale,y=value=>(value-box.y)/scale;
    const lines=[];
    for(const p of page.querySelectorAll('p[data-paragraph]')){
      if(p.closest('header,footer,.word-page-notes'))continue;
      const range=document.createRange(),walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      let line;
      for(let n;n=walk.nextNode();){
        if(n.parentElement.closest('[aria-hidden=true],button'))continue;
        for(let i=0;i<n.length;i++){
          range.setStart(n,i);
          range.setEnd(n,i+1);
          const r=range.getBoundingClientRect();
          if(!r.width)continue;
          if(!line || Math.abs(y(r.bottom)-line.bottom)>5){
            line={text:'',left:x(r.left),right:x(r.right),bottom:y(r.bottom)};
            lines.push(line);
          }
          line.text+=n.data[i];
          line.right=x(r.right);
        }
      }
    }
    const boxes=Array.from(page.querySelectorAll('td,.word-floating-layer [data-word-picture]'),e=>{
      const r=e.getBoundingClientRect();
      return {kind:e.tagName,left:x(r.x),right:x(r.right),bottom:y(r.bottom)};
    });
    return {width,height:parseFloat(page.style.minBlockSize),label:page.dataset.pageLabel,boxes,lines};
  });
}
const compact=page=>[page.width,page.height,page.label,page.lines.map(line=>line.text),page.boxes.map(b=>b.kind)];
export async function checkOutput(context,name=unitFixtures[0]) {
  const {evaluate,call,mouseClick,until,shot,passed,savedChecklistSamples:out}=context;
  const test=probe(context,name);
  await test.open();
  const probeAt=async(w,dpr,z)=>{
    await call('Emulation.setDeviceMetricsOverride',{width:w,height:910,screenWidth:w,screenHeight:910,deviceScaleFactor:dpr,mobile:false});
    await evaluate("(()=>{const s=document.querySelector('.word-zoom-controls input[type=range]');s.value='"+z+"';s.dispatchEvent(new Event('input'));return true})()");
    await evaluate("document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))");
    const geom=await evaluate('('+coordinates.toString()+')()');
    const ast=await test.pages('pages-'+w+'-'+dpr+'-'+z);
    test.report('geometry-'+w+'-'+dpr+'-'+z,geom);
    assert.equal(geom.length,ast.length);
    return {geom,ast:ast.map(p=>[p.label,p.paper,p.metrics,p.items])};
  };
  const before=await probeAt(1570,1,100);
  const { zoom, scale }=await evaluate("(()=>{const s=getComputedStyle(document.querySelector('.document-body .office-page[data-document-page]'));return {zoom:Number(s.zoom),scale:Number(s.scale)}})()");
  const deviceScale=process.env.MOKREW_DOCX_RENDER_SCALE==='2'?2:1;
  assert.ok(Math.abs(zoom*deviceScale-1)<.0001 && Math.abs(zoom*scale-1)<.0001,JSON.stringify({deviceScale,zoom,scale}));
  const stats={};
  for(const args of [[820,2,100],[1010,2,75],[1550,1,125],[1570,1,100]]){
    const next=await probeAt(...args);
    const key=args.join('-');
    assert.deepEqual(next.ast,before.ast);
    const same=JSON.stringify(next.geom.map(compact))===JSON.stringify(before.geom.map(compact));
    const deltas=[];
    for(const [index,row] of next.geom.entries()){
      for(const kind of ['lines','boxes'])for(const [i,b] of row[kind].entries()){
        const ref=before.geom[index][kind][i];
        for(const prop of ['left','right','bottom'])if(ref)deltas.push(Math.abs(b[prop]-ref[prop]));
      }
    }
    stats[key]={same,maxError:Math.max(...deltas)};
    console.log(key,stats[key]);
    test.report('comparison',stats);
  }
  await shot('docx-output-metrics');
  await evaluate('('+collectDownloads.toString()+')()');
  try {
    await mouseClick('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
    const button='dialog.word-print-preview[open] [data-word-print-export-pdf]:enabled';
    await until(()=>evaluate('Boolean(document.querySelector('+JSON.stringify(button)+'))'),'print preview');
    const labels=await evaluate("Array.from(document.querySelectorAll('.word-print-sheets .word-print-paper'),p=>p.dataset.wordPrintLabel)");
    assert.deepEqual(labels,before.geom.map(g=>g.label));
    await mouseClick(button);
    await until(()=>evaluate('typeof window.docxThemePdf==="string"'),'export bytes');
    const pdf=Buffer.from(await evaluate('window.docxThemePdf'),'base64');
    if(out)writeFileSync(join(out,'output.pdf'),pdf);
    const exportPages=await renderedPages(pdf);
    assert.equal(exportPages.length,before.geom.length);
    test.report('physical',checkPhysicalUnits(join(context.project,name),before,exportPages));
    test.report('output',{visible:process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1',deviceScale,zoom,scale,before,exportPages});
    // Point this at the same scenario's output.json from the other native
    // scale. The compositor override alone cannot exercise native rounding.
    const referencePath=process.env.MOKREW_DOCX_OUTPUT_REFERENCE;
    if(referencePath){
      const ref=JSON.parse(readFileSync(referencePath,'utf8'));
      assert.notEqual(ref.deviceScale,deviceScale);
      assert.deepEqual(before,ref.before);
      assert.deepEqual(exportPages,ref.exportPages);
    }
  } finally { await evaluate('window.docxFinishTheme()') }
  assert.ok(Object.values(stats).every(s=>s.same && s.maxError<1));
  passed('DOCX-K-113','DOCX-K-130','DOCX-K-220');
}
