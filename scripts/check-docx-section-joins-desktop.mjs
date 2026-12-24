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
// Compare the chapter owning a physical sheet with the ranges flowing through it.
// Work on independent file-tree copies with the original stories and relationships.
import assert from 'node:assert/strict';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';
export {mixed} from './check-docx-story-paper-desktop.mjs';
import {mixed} from './check-docx-story-paper-desktop.mjs';
const columns='<w:cols w:num="2" w:space="400" w:sep="1"/>';
function section(n,type,extra=''){
  const header=(which,id)=>'<w:headerReference w:type="'+which+'" r:id="rId'+id+'"/>';
  const footer=which=>'<w:footerReference w:type="'+which+'" r:id="rId9"/>';
  return '<w:sectPr>'+header('default',n?11:10)+(n?header('first',12):'')+
    footer('default')+(n?footer('first'):'')+'<w:type w:val="'+type+'"/>'+
    '<w:pgSz w:w="8400" w:h="9600"/><w:pgMar w:left="600" w:right="600" w:top="960" w:bottom="960" w:header="330" w:footer="330"/>'+
    extra+(n?'<w:titlePg/>':'')+'</w:sectPr>';
}
function p(n,text,sect=''){
  return '<w:p w14:paraId="6FE2'+String(n).padStart(4,'0')+'"><w:pPr><w:snapToGrid w:val="0"/>'+
    '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>'+sect+'</w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';
}
const body=(xml,replacement)=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+replacement+'</w:body>');
const sid=n=>'word:section:'+n;
function inspect(){
  return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),paper=>{
    const rect=paper.getBoundingClientRect();
    const blocks=Array.from(paper.querySelectorAll('p[data-paragraph]')).filter(p=>!p.closest('header,footer')).map(p=>({
      text:p.textContent,top:p.getBoundingClientRect().top-rect.top,bottom:p.getBoundingClientRect().bottom-rect.top,
      owner:p.closest('.word-section-flow')?.dataset.wordSection||paper.dataset.wordSection,
    }));
    return {index:+paper.dataset.documentPage,section:paper.dataset.wordSection,label:paper.dataset.pageLabel,
      blank:paper.hasAttribute('data-blank-section-page'),header:paper.querySelector('header')?.textContent||'',
      page:paper.querySelector('footer [data-word-page-field="PAGE"]')?.textContent||'',blocks,
      balance:paper.querySelector('[data-word-balanced]')?.dataset.wordBalanced};
  });
}
async function sequence(c,key,seed,verify,command,assertSaved){
  const {test,d,start,reopen,capture}=sample(c,mixed[0],key);
  test.prepare(xml=>body(xml,seed));
  await start();
  async function read(label,changed){
    await c.evaluate('document.fonts.ready.then(()=>new Promise(r=>requestAnimationFrame(()=>r(true))))');
    await c.until(async()=>{
      const view=await c.evaluate('('+inspect+')()');
      return key==='continuous'?view.length===(changed?2:1):view.length===6&&view[1].blank!==changed;
    },key+' '+label+' physical section transition');
    const pages=await test.pages(key+'-'+label);
    const view=await c.evaluate('('+inspect+')()');
    await capture(label,{view});
    assert.deepEqual(view.map(v=>v.index),view.map((_,i)=>i+1));
    assert.deepEqual(view.map(v=>[v.label,v.blank]),pages.map(pg=>[pg.label,pg.blank]));
    verify(view,changed,pages);
    await c.shot(key+'-'+label);
    return view;
  }
  const before=await read('base',false);
  await test.edit({kind:'word.setSectionLayout',sectionId:sid(1),...command});
  const after=await read('edited',true);
  await d.history('撤销');assert.deepEqual(await read('undo',false),before);
  await d.history('重做');assert.deepEqual(await read('redo',true),after);
  const xml=await reopen();assertSaved(xml);
  assert.deepEqual(await read('cold',true),after);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await c.evaluate('Boolean(document.querySelector('+JSON.stringify(edit)+'))'))await c.mouseClick(edit);
  const selector='.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]';
  await d.observe(selector);await c.mouseClick(selector);
  const sheets=await c.until(async()=>{
    const rows=await c.evaluate("Array.from(document.querySelectorAll('.word-print-sheets .word-print-paper'),e=>[+e.dataset.wordPrintPage,e.dataset.wordPrintLabel,e.querySelector('header')?.textContent||''])");
    return rows.length===after.length&&rows;
  },key+' print sheets');
  await capture('print',{sheets});
  assert.deepEqual(sheets,after.map(p=>[p.index,p.label,p.header]));
  await c.shot(key+'-print');
}
const first='SECTION A / PORTRAIT',next='SECTION B / FIRST PAGE';
export async function continuousJoin(c){
  const entries=Array.from({length:12},(_,i)=>'Entry '+(i+1));
  const seed=entries.map((name,i)=>p(i,name,i===11?section(0,'nextPage',columns):'')).join('')+
    p(12,'New section')+section(1,'continuous');
  await sequence(c,'continuous',seed,(view,separate,pages)=>{
    assert.deepEqual(view.map(p=>p.header),separate?[first,next]:[first]);
    assert.deepEqual(view.map(p=>p.page),separate?['1','2']:['1']);
    assert.equal(view[0].balance,'6,12');
    const blocks=view.flatMap(p=>p.blocks);
    assert.deepEqual(blocks.map(p=>p.text),[...entries,'New section']);
    assert.deepEqual(blocks.map(p=>p.owner),[...entries.map(()=>sid(0)),sid(1)]);
    assert.ok(Math.abs(blocks[5].bottom-blocks[11].bottom)<1);
    if(!separate)assert.ok(Math.abs(blocks[11].bottom-blocks[12].top)<1);
    else assert.ok(pages[1].paper.width>pages[1].paper.height);
  },{pageWidth:480,pageHeight:420,orientation:'landscape'},xml=>{
    assert.match(xml,/w:orient="landscape"/u);assert.match(xml,/w:type w:val="continuous"/u);
  });
  c.passed('FL-13');
}
export async function parityJoin(c){
  const start=(n,format)=>'<w:pgNumType w:fmt="'+format+'"'+(n?' w:start="'+n+'"':'')+'/>';
  const seed=p(0,'A',section(0,'nextPage',start(5,'decimal')))+p(1,'B',section(1,'oddPage',start(8,'lowerRoman')))+
    p(2,'C',section(2,'evenPage',start(0,'upperRoman')))+p(3,'D')+section(3,'evenPage',start(3,'decimalZero'));
  await sequence(c,'parity',seed,(view,changed)=>{
    const blanks=changed?[3,5]:[2,5];
    assert.deepEqual(view.filter(p=>p.blank).map(p=>p.index),blanks);
    assert.deepEqual(view.flatMap(p=>p.blocks.map(b=>b.text)),['A','B','C','D']);
    assert.deepEqual(view.map(p=>p.header),changed?[first,next,'',next,'',next]:[first,'',next,next,'',next]);
    assert.deepEqual(view.map(p=>p.label),changed?['5','viii','ix','X','XI','03']:['5','6','viii','IX','X','03']);
    assert.deepEqual(view.map(p=>p.page),view.map(p=>p.blank?'':p.label));
  },{sectionStart:'evenPage'},xml=>{
    assert.equal(xml.match(/w:type w:val="evenPage"/gu)?.length,3);
    assert.doesNotMatch(xml,/w:val="oddPage"/u);
  });
  c.passed('FL-14');
}
