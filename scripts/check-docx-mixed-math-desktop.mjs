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
import { probe } from './check-docx-page-geometry-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const mathNarrowFiles=['docx-33-reservoir-flow-equations.docx'];
export const mathWindowFiles=['docx-01-operations-handbook.docx'];
const page='.document-body .office-page[data-document-page]';
const id=i=>'word:para:'+(15400000+i);
const line=i=>page+' p[data-paragraph="'+id(i)+'"]';
const run=t=>'<w:r><w:t>'+t+'</w:t></w:r>';
const term=t=>'<m:r><m:t>'+t+'</m:t></m:r>';
const para=(i,content,pr='')=>'<w:p w14:paraId="'+(15400000+i)+'"><w:pPr>'+pr+
  '<w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="120" w:lineRule="auto" w:line="270"/></w:pPr>'+content+'</w:p>';
const expression=(numerator,block=false)=>{
  const eq='<m:oMath><m:sSubSup><m:e><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>'+
    '<m:e><m:f><m:num>'+term(numerator)+'</m:num><m:den>'+term('α+2')+'</m:den></m:f></m:e></m:rad></m:e>'+
    '<m:sub>'+term('i')+'</m:sub><m:sup>'+term('n')+'</m:sup></m:sSubSup></m:oMath>';
  return block?'<m:oMathPara>'+eq+'</m:oMathPara>':eq;
};
const section=(cols=1)=>'<w:sectPr><w:pgSz w:w="8400" w:h="11300"/><w:pgMar w:left="980" w:right="980" w:top="620" w:bottom="620" w:header="180" w:footer="180" w:gutter="0"/>'+
  '<w:cols w:num="'+cols+'" w:space="720"/></w:sectPr>';
const body=(xml,blocks)=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+blocks+'</w:body>');
const settle=c=>c.evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
const read=(c,fn,root=page)=>c.evaluate('('+fn.toString()+')('+JSON.stringify(root)+')');
async function preview(c,measure,key){
  await c.mouseClick('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
  const root='.word-print-sheets .word-print-paper';
  await c.until(()=>c.evaluate('Boolean(document.querySelector('+JSON.stringify(root+' math')+'))'),'printed formula');
  await settle(c);
  const result=await read(c,measure,root);
  await c.shot(key+'-print');
  await c.evaluate('document.querySelector("dialog.word-print-preview[open]").close()');
  return result;
}
function narrowGeometry(root){
  const sheet=document.querySelector(root),box=sheet.getBoundingClientRect();
  const px=value=>Math.round(value*sheet.offsetWidth/box.width*10)/10;
  const rows=Array.from(sheet.querySelectorAll('p')).filter(p=>p.textContent.trim());
  return rows.map(p=>{
    const m=p.querySelector('math'),f=m?.querySelector('msubsup msqrt mfrac');
    const b=p.getBoundingClientRect(),rect=n=>n.getBoundingClientRect();
    const text=document.createTreeWalker(p,NodeFilter.SHOW_TEXT).nextNode(),range=document.createRange();
    range.selectNodeContents(text);
    const glyph=rect(range);
    if(f)range.selectNodeContents(document.createTreeWalker(f.children[0],NodeFilter.SHOW_TEXT).nextNode());
    const widthInk=px(rect(range).width);
    if(f)range.setStart(range.endContainer,range.endOffset-1);
    const terminal=rect(range);
    return {text:p.textContent,height:px(b.height),top:px(b.top-box.top),width:px(b.width),bottom:px(b.bottom-box.top),
      ...(m?{display:m.getAttribute('display'),topInk:px(rect(m).top-b.top),bottomInk:px(b.bottom-rect(m).bottom),
        fraction:!!f,sub:m.querySelector('msubsup')?.children[1].textContent,sup:m.querySelector('msubsup')?.children[2].textContent,
        numY:px(rect(f.children[0]).bottom-b.top),denY:px(rect(f.children[1]).top-b.top),
        midText:px((glyph.bottom+glyph.top)/2-b.top),widthInk,terminal:px(terminal.width),end:px(terminal.right-box.left),sheet:px(box.width),natural:m.scrollWidth,overflow:p.hasAttribute('data-word-equation-overflow')}:{}),
    };
  });
}
export async function checkMathNarrowFlow(c){
  const t=probe(c,mathNarrowFiles[0]),d=localDocxDriver(c);
  const wide='MATHEMATICALOVERFLOWPLUSONE';
  t.prepare(xml=>body(xml,para(0,run('Ax'))+para(1,run('A')+expression('x')+run('B'))+
    para(2,expression(wide,true))+para(3,run('Target'))+section(3)));
  await t.open();await settle(c);
  const assertRows=(rows,expected,print=false)=>{
    const [normal,inline,display,tail]=rows;
    assert.equal(tail.text,expected);
    assert.equal(inline.display,'inline');assert.equal(display.display,'block');
    for(const r of [inline,display]){
      assert.ok(r.fraction&&r.sub==='i'&&r.sup==='n');
      assert.ok(r.height>normal.height+4&&r.topInk>=-1&&r.bottomInk>=-1,JSON.stringify(r));
      assert.ok(r.numY<r.denY);
      assert.ok(r.terminal>1&&r.end<=r.sheet&&r.end>=r.widthInk,JSON.stringify(r));
    }
    assert.ok(inline.midText>inline.numY-4&&inline.midText<inline.denY+4,JSON.stringify(inline));
    assert.ok(!inline.overflow&&(print||display.overflow)&&Math.max(display.widthInk,display.natural)>display.width&&display.width<135);
    assert.ok(tail.top>=display.bottom-.1&&display.top>=inline.bottom-.1);
  };
  const start=await read(c,narrowGeometry);t.report('narrow-start',start);assertRows(start,'Target');
  const pages=await t.pages('narrow-pages');
  assert.ok(pages.some(p=>p.metrics.decisions.some(a=>a.reason==='equation-overflow'&&a.required>a.available)));
  await c.shot('math-narrow');
  await d.clickGlyph(line(3),1);await d.typing('9');
  const has=s=>w=>w.blocks.find(b=>b.id===id(3)).text===s;
  await c.until(async()=>has('T9arget')(await d.word()),'edit directly below the fraction');
  await d.roundtrip(has('Target'),has('T9arget'));
  const print=await preview(c,narrowGeometry,'math-narrow');t.report('narrow-print',print);assertRows(print,'T9arget',true);
  await t.reopen();await settle(c);
  const cold=await read(c,narrowGeometry);t.report('narrow-cold',cold);assertRows(cold,'T9arget');
  assert.deepEqual(cold.slice(0,3),start.slice(0,3));
  c.passed('FL-26');
}


function objects(root){
  const sheet=document.querySelector(root),box=sheet.getBoundingClientRect();
  const px=v=>Math.round(v*sheet.offsetWidth/box.width*10)/10;
  const shape=node=>{
    const b=node.getBoundingClientRect();
    return [px(b.left-box.left),px(b.top-box.top),px(b.width),px(b.height)];
  };
  const math=sheet.querySelector('math');
  const image=sheet.querySelector('img');
  const serial=Array.from(sheet.querySelectorAll('p')).find(p=>p.textContent.startsWith('LOT'));
  const range=new Range();
  range.selectNodeContents(serial);
  const lines=[...range.getClientRects()].filter(r=>r.width>0&&r.height>0);
  const numerator=math.querySelector('mfrac').firstElementChild;
  const text=document.createTreeWalker(numerator,NodeFilter.SHOW_TEXT).nextNode();
  range.setStart(text,text.length-1);range.setEnd(text,text.length);
  return {width:px(box.width),height:px(box.height),equation:shape(math),equationEnd:shape(range),
    span:shape(math.closest('p')),formula:math.textContent,
    picture:shape(image),src:[image.naturalWidth,image.naturalHeight],word:serial.textContent,
    lines:lines.length,inside:lines.every(r=>r.left>=box.left&&r.right<=box.right&&r.bottom<=box.bottom),
    text:shape(serial),label:serial.nextElementSibling?.textContent};
}
export async function checkMathObjectWindow(c){
  const name=mathWindowFiles[0],t=probe(c,name),d=localDocxDriver(c);
  const code='LOT'+('MWK0123456789'.repeat(16))+'END';
  const formula='TIMESWIDEOVERFLOWSAMPLE';
  t.prepare(xml=>{
    const drawing=xml.match(/<w:drawing><wp:inline[\s\S]*?<\/wp:inline><\/w:drawing>/u)?.[0];
    assert.ok(drawing);
    const image=drawing.replaceAll('cx="5532120" cy="2285006"','cx="2766060" cy="1142503"');
    const flow=para(0,expression(formula,true),'<w:ind w:right="3150"/>')+para(1,'<w:r>'+image+'</w:r>')+
      para(2,run(code))+para(3,run('Tail'));
    const extra=Array.from({length:101},(_,i)=>para(i+4,run('End station '+i),'<w:pageBreakBefore/>')).join('');
    return body(xml,flow+extra+section());
  });
  const take=async(label,root=page)=>{
    // The last font load may replace the page that owned the first
    // decoded image. Verify the image belonging to the measured page.
    await settle(c);
    const data=await c.until(async()=>{
      const frame=await read(c,objects,root);
      return frame.src.every(n=>n>0)&&frame;
    },'load the inline picture '+label);
    t.report(label,data);
    return data;
  };
  const matches=(a,b,tail='Tail')=>{
    assert.equal(a.word,code);assert.equal(a.label,tail);assert.ok(a.lines>3&&a.inside);
    assert.equal(a.formula,formula+'α+2in');
    assert.ok(a.equationEnd[2]>1&&a.equationEnd[0]>a.span[0]+a.span[2]&&a.equationEnd[0]+a.equationEnd[2]<=a.width);
    assert.ok(a.src.every(n=>n>0)&&a.picture[2]>270&&a.picture[3]>100);
    assert.ok(a.picture[1]>=a.equation[1]+a.equation[3]-1&&a.text[1]>=a.picture[1]+a.picture[3]-1);
    if(b)for(const key of ['equation','equationEnd','picture','text'])for(const [i,value]of a[key].entries())
      assert.ok(Math.abs(value-b[key][i])<1.5,key+' '+i+': '+value+' vs '+b[key][i]);
  };
  await c.resize(1560,960);await c.openOffice(name,page);
  const first=await take('objects-first');
  matches(first);
  const control='.document-reading-controls:not([hidden]) .page-controls input[type="number"]';
  const count=await c.evaluate('document.querySelectorAll('+JSON.stringify(page)+').length');
  assert.equal(count,102);
  await c.valueOf(control,String(count));
  await c.until(()=>c.evaluate('document.querySelector(".document-body").textContent.includes("End station 100")&&!document.querySelector(".document-body .office-page math")'),'unmount first page on scroll');
  await c.shot('objects-last');
  await c.valueOf(control,'1');
  const back=await take('objects-returned');matches(back,first);
  await c.shot('objects-returned');
  await c.mouseClick('button.document-mode[aria-label="编辑"]');
  const eq=line(0)+' [data-word-equation-ordinal]',pic=line(1)+' [data-word-picture]';
  await d.observe(eq);await d.observe(pic);
  matches(await take('objects-editing'),first);
  await c.mouseClick(eq+' msqrt');
  await d.observe(eq+'[data-selected]');await c.shot('objects-equation');
  await c.mouseClick(pic);await d.observe(pic+'[data-selected]');await c.shot('objects-image');
  await d.press('Escape','Escape',27);
  const marked=await d.select(line(2),line(2),8,code.length-3);
  assert.equal(marked,code.slice(8,-3));await c.shot('objects-selection');
  await d.clickGlyph(line(3),2);await d.typing('9');
  const has=s=>w=>w.blocks.find(b=>b.id===id(3)).text===s;
  await c.until(async()=>has('Ta9il')(await d.word()),'edit below the long identifier');
  await d.roundtrip(has('Tail'),has('Ta9il'));
  const print=await preview(c,objects,'objects');
  t.report('objects-preview',print);matches(print,first,'Ta9il');
  await t.reopen();
  const reopened=await take('objects-reopened');matches(reopened,first,'Ta9il');
  t.report('objects-actions',{count,unmounted:true,selected:['equation','picture',marked],history:['Tail','Ta9il'],cold:true});
  c.passed('LY-15');
}
