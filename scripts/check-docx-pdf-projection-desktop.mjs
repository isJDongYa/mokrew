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
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas} from '@napi-rs/canvas';
import {getDocument} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver,paperPictureFixtures} from './check-docx-visual-desktop.mjs';
import {collectDownloads} from './check-docx-theme-print-desktop.mjs';

export {paperPictureFixtures};
const heading='Gate intake';
const fixed='Control line';
const marked='zzpreedit';
const id=n=>'word:para:23B0000'+n;
const run=(value,r='')=>'<w:r><w:rPr>'+r+'<w:sz w:val="28"/></w:rPr><w:t>'+value+'</w:t></w:r>';
const paragraph=(n,body,pr='')=>'<w:p w14:paraId="23B0000'+n+'"><w:pPr>'+pr+'</w:pPr>'+body+'</w:p>';
function input(xml){
  const image=xml.match(/<w:drawing>[\s\S]*?<\/w:drawing>/u)?.[0];
  assert.ok(image);
  const translucent=image.replace(/<a:blip\b([^>]*)\/>/u,'<a:blip$1><a:alphaModFix amt="50000"/></a:blip>');
  assert.notEqual(translucent,image);
  const bookmark='<w:bookmarkStart w:id="3" w:name="GateHeading"/>';
  const title=run(heading,'<w:rFonts w:asciiTheme="majorAscii" w:hAnsiTheme="majorHAnsi"/><w:color w:val="4F81BD" w:themeColor="accent1"/>');
  const direct=run(fixed,'<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="AE4C29"/>');
  const ref='<w:fldSimple w:instr=" REF GateHeading ">'+run('OBSOLETE')+'</w:fldSimple>';
  const total='<w:fldSimple w:instr=" NUMPAGES ">'+run('98')+'</w:fldSimple>';
  const body=paragraph(1,bookmark+title+'<w:bookmarkEnd w:id="3"/>')+paragraph(2,direct)+
    paragraph(3,run('שלום','<w:rFonts w:cs="Arial"/><w:rtl/>'),'<w:bidi/>')+
    paragraph(4,run('Heading=')+ref)+paragraph(5,run('Sheets=')+total)+
    paragraph(6,'<w:r>'+translucent+'</w:r>')+
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="960" w:left="960" w:right="960" w:bottom="960"/></w:sectPr>';
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>');
}

function inspect(selector){
  return [...document.querySelectorAll(selector)].map(page=>{
    const box=page.getBoundingClientRect();
    const data=el=>{
      const r=el.getBoundingClientRect(),css=getComputedStyle(el);
      const bounds=[(r.left-box.left)/box.width,(r.top-box.top)/box.height,r.width/box.width,r.height/box.height];
      return {value:el.textContent,font:css.fontFamily,color:css.color,opacity:css.opacity,dir:css.direction,bounds};
    };
    return {runs:[...page.querySelectorAll('p[data-paragraph] .word-run')].map(data),
      // The source bitmap extends past the visible crop rectangle.
      pictures:[...page.querySelectorAll('.word-picture-surface')].map(frame=>({
        ...data(frame),opacity:getComputedStyle(frame.querySelector('img')).opacity
      }))};
  });
}

async function analyze(bytes,preview,write){
  const task=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
  try{
    const pdf=await task.promise,results=[];
    assert.equal(pdf.numPages,preview.length);
    for(let n=1;n<=pdf.numPages;n++){
      const page=await pdf.getPage(n),viewport=page.getViewport({scale:2});
      const canvas=createCanvas(viewport.width,viewport.height),ctx=canvas.getContext('2d');
      await page.render({canvas,canvasContext:ctx,viewport}).promise;
      const {items,styles}=await page.getTextContent({disableNormalization:true});
      const lines=items.filter(x=>x.str?.trim()).map(({str,dir,transform,fontName,width})=>({
        str,dir,x:transform[4],y:transform[5],width,font:styles[fontName].fontFamily,face:page.commonObjs.get(fontName).name
      }));
      const colors=preview[n-1].pictures.map(({bounds:[left,top,w,h]})=>{
        const pixels=ctx.getImageData(Math.round(left*canvas.width)+1,Math.round(top*canvas.height)+1,
          Math.round(w*canvas.width)-2,Math.round(h*canvas.height)-2).data;
        let min=255,max=0;
        for(let i=0;i<pixels.length;i+=4){
          min=Math.min(min,pixels[i],pixels[i+1],pixels[i+2]);max=Math.max(max,pixels[i],pixels[i+1],pixels[i+2]);
        }
        return {min,max};
      });
      write(n+'.png',canvas.toBuffer('image/png'));
      results.push({box:page.view,lines,colors});
      page.cleanup();
    }
    return results;
  }finally{await task.destroy()}
}
async function faces(c,selector){
  const {root}=await c.call('DOM.getDocument');
  const {nodeIds}=await c.call('DOM.querySelectorAll',{nodeId:root.nodeId,selector:selector+' p[data-paragraph] .word-run'});
  const result=[];
  for(const nodeId of nodeIds.slice(0,2)){
    const {fonts}=await c.call('CSS.getPlatformFontsForNode',{nodeId});
    result.push(fonts.filter(f=>f.glyphCount>0).map(f=>f.postScriptName));
  }
  return result;
}
const clean=x=>x.replace(/\s+/gu,'');
async function capture(c,t,d,tag,count,preedit=false){
  const {evaluate,mouseClick,until,savedChecklistSamples:out}=c;
  const screen='.document-body .office-page[data-document-page]';
  const print='.word-print-sheets .word-print-paper';
  const pages=selector=>evaluate('('+inspect+')('+JSON.stringify(selector)+')');
  await until(async()=>(await pages(screen)).length===count,'reflow '+tag);
  const original=await pages(screen),physical=await faces(c,screen);
  const before=await d.status();
  if(preedit){
    await d.clickGlyph('.document-body p[data-paragraph="'+id(2)+'"]',2);
    await c.call('Input.imeSetComposition',{text:marked,selectionStart:marked.length,selectionEnd:marked.length});
    await until(()=>evaluate('document.querySelector(".document-body").textContent.includes("'+marked+'")'),'native marked range');
    await c.shot(tag+'-marked');
  }
  const button='dialog.word-print-preview[open] [data-word-print-export-pdf]:enabled';
  await evaluate('('+collectDownloads+')()');
  try{
    await mouseClick('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
    await until(()=>evaluate('Boolean(document.querySelector('+JSON.stringify(button)+'))'),'output ready');
    const paper=await pages(print);
    const printed=await faces(c,print);
    t.report(tag+'-paper',{original,paper,physical,printed});
    assert.deepEqual(printed,physical);
    assert.ok(await evaluate('document.querySelector("[data-word-print-option=fields]").checked'));
    assert.equal(paper.length,count);
    await c.shot(tag+'-preview');await mouseClick(button);
    await until(()=>evaluate('typeof window.docxThemePdf==="string"'),'PDF projected');
    const bytes=Buffer.from(await evaluate('window.docxThemePdf'),'base64');
    const write=(name,b)=>writeFileSync(join(out,tag+'-'+name),b);
    write('output.pdf',bytes);
    const results=await analyze(bytes,paper,write);
    t.report(tag+'-output',results);
    await evaluate(`(()=>{
      const dialog=document.querySelector('dialog.word-print-preview[open]');
      window.pdfCloseState=null;
      dialog.addEventListener('click',()=>window.pdfCloseState=[dialog.open,dialog.getClientRects().length],{once:true});
    })()`);
    await mouseClick('dialog.word-print-preview[open] button[aria-label="关闭"]');
    assert.deepEqual(await evaluate('window.pdfCloseState'),[false,0]);
    await until(()=>evaluate('!document.querySelector("dialog.word-print-preview[open]")'),'dismiss PDF');
    const after=await d.status();
    for(const key of ['revision','dirty','cursor'])assert.equal(after[key],before[key],key);
    assert.equal((await t.read({scope:'paragraph',id:id(2)})).text,fixed);
    assert.equal((await t.read({scope:'paragraph',id:id(4)})).text,'Heading=OBSOLETE');
    const first=data=>[heading,fixed].map(value=>data[0].runs.find(r=>r.value===value));
    for(const [i,run] of first(paper).entries()){
      const source=first(original)[i];
      assert.equal(run.color,source.color);assert.equal(run.font,source.font);
      for(const [k,n] of run.bounds.entries())assert.ok(Math.abs(n-source.bounds[k])<.002,JSON.stringify([source,run]));
    }
    const read=results.map(r=>clean(r.lines.map(t=>t.str).join('')));
    const expected=['GateintakeControllineשלום','Heading=GateintakeSheets='+count];
    assert.deepEqual(read,count===2?expected:[expected.join('')]);
    assert.ok(results[0].lines.some(x=>x.dir==='rtl' && x.str.includes('שלום')));
    for(const {box,lines}of results){
      assert.deepEqual(box,[0,0,612,792]);
      assert.ok(lines.every(l=>l.x>=0&&l.x+l.width<=612&&l.y>=0&&l.y<=792));
    }
    assert.deepEqual(results[0].lines.slice(0,2).map(l=>[l.face.slice(l.face.indexOf('+')+1)]),physical);
    assert.equal(paper.at(-1).pictures[0].opacity,'0.5');
    const [{min,max}]=results.at(-1).colors;
    assert.ok(min>=115&&min<200&&max>200);
    return results;
  }finally{await evaluate('window.docxFinishTheme()')}
}

export async function checkProjection(c){
  const d=localDocxDriver(c),t=probe(c,paperPictureFixtures[0]);
  t.prepare(input);await t.open();
  await c.call('DOM.enable');await c.call('CSS.enable');
  const fonts=async()=>Promise.all([1,2].map(async n=>(await t.read({scope:'paragraph',id:id(n),explainFormat:true})).runs[0]));
  const baseline=await fonts();
  await capture(c,t,d,'initial',1,true);
  const theme={kind:'word.setDocumentTheme',colors:{accent1:'#266847'},fonts:{major:{latin:'Georgia'}}};
  await t.edit({kind:'document.batch',commands:[theme,{kind:'word.setParagraphFormat',paragraphId:id(4),paragraphFormat:{pageBreakBefore:true}}]});
  const themed=w=>w.blocks[0].runs[0].asciiFont==='Georgia'&&w.blocks[3].paragraphFormat.pageBreakBefore;
  await c.until(async()=>themed(await d.word()),'new theme and second sheet');
  await d.roundtrip(w=>w.blocks[0].runs[0].asciiFont===baseline[0].asciiFont&&!w.blocks[3].paragraphFormat?.pageBreakBefore,themed);
  const applied=await fonts();
  t.report('fonts',{baseline,applied});
  assert.deepEqual(applied[1],baseline[1]);
  assert.deepEqual(applied[0].fontReferences,baseline[0].fontReferences);
  assert.equal(applied[0].fontReferences.asciiTheme,'majorAscii');
  assert.equal(applied[0].themeColor,'accent1');assert.equal(applied[0].color,'#266847');
  assert.equal(applied[0].asciiFont,'Georgia');
  const output=await capture(c,t,d,'reflow',2);
  assert.match(output[0].lines[0].face,/Georgia/iu);
  await t.reopen();
  const edit='button.document-mode[aria-label="编辑"]';
  if(await c.evaluate('Boolean(document.querySelector('+JSON.stringify(edit)+'))'))await c.mouseClick(edit);
  await d.observe('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
  assert.deepEqual(await fonts(),applied);
  await c.shot('cold-edit');
  assert.deepEqual(await capture(c,t,d,'reopen',2),output);
  c.passed('LY-18','ED-15');
}
