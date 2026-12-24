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
// Numbered headings must survive moving a complete range, renumbering,
// reopening and pagination. Read through the same live session after each action.
import assert from 'node:assert/strict';
import {strToU8,strFromU8} from 'fflate';
import {open,mixed,field,floating} from './check-docx-story-paper-desktop.mjs';
export {mixed};
function chapterSource(xml,parts){
  const name='word/numbering.xml';
  const data=strFromU8(parts[name]),number=372;
  assert.doesNotMatch(data,/w:(?:abstractNumId|numId)="372"/u);
  // Deliberate literal prefix and period. Neither belongs to the chapter value.
  const definition='<w:abstractNum w:abstractNumId="'+number+'"><w:lvl w:ilvl="0"><w:start w:val="4"/>'+
    '<w:numFmt w:val="upperLetter"/><w:lvlText w:val="Unit %1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>';
  const entry='<w:num w:numId="'+number+'"><w:abstractNumId w:val="'+number+'"/></w:num>';
  parts[name]=strToU8(data.replace(/<w:num\b/u,definition+'<w:num').replace('</w:numbering>',entry+'</w:numbering>'));
  const text=value=>'<w:r><w:t>'+value+'</w:t></w:r>';
  const fld=code=>'<w:fldSimple w:instr="'+code+'">'+text('999')+'</w:fldSimple>';
  const chapter=(i,title)=>'<w:p w14:paraId="581B000'+i+'"><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/>'+
    '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="372"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr>'+
    '<w:bookmarkStart w:id="'+i+'" w:name="To'+title+'"/>'+text(title)+'<w:bookmarkEnd w:id="'+i+'"/></w:p>'+
    '<w:p w14:paraId="581B001'+i+'">'+text('Body '+title+' ')+fld('PAGE')+'</w:p>';
  const header='word/header1.xml';
  parts[header]=strToU8(strFromU8(parts[header]).replace('</w:p>',text(' | ')+['PAGE','SECTION','SECTIONPAGES','NUMPAGES'].map(fld).join(text(' | '))+'</w:p>'));
  const seed='<w:body><w:p w14:paraId="581B0000">'+text('Beta page ')+fld('PAGEREF ToBeta')+text(' / Alpha page ')+fld('PAGEREF ToAlpha')+'</w:p>'+
    chapter(1,'Alpha')+chapter(2,'Beta')+
    '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/><w:footerReference w:type="default" r:id="rId9"/>'+
    '<w:pgSz w:w="9600" w:h="12600"/><w:pgMar w:left="900" w:top="1080" w:right="900" w:bottom="1080" w:header="400" w:footer="400"/>'+
    '<w:pgNumType w:start="17" w:fmt="lowerRoman" w:chapStyle="1" w:chapSep="colon"/>'+
    '</w:sectPr></w:body>';
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,seed);
}
function inspect(){
  return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),paper=>({
    physical:+paper.dataset.documentPage,label:paper.dataset.pageLabel,footer:paper.querySelector('footer [data-word-page-field="PAGE"]')?.textContent,
    header:Array.from(paper.querySelectorAll('header [data-word-page-field]'),n=>[n.dataset.wordPageField,n.textContent]),
    ref:Array.from(paper.querySelectorAll('[data-word-page-field="PAGEREF"]'),n=>n.textContent),
    body:paper.querySelector(':scope > p[data-paragraph] [data-word-page-field="PAGE"]')?.textContent,
    paragraphs:Array.from(paper.querySelectorAll('p[data-paragraph]')).filter(p=>!p.closest('header,footer')).map(p=>[p.dataset.paragraph,p.textContent]),
  }));
}
export async function chapterNumbers(c){
  const t=await open(c,mixed[0],'chapter-numbers',chapterSource);
  const {test,d}=t;
  const first='word:para:581B0001',second='word:para:581B0002';
  const verify=async(label,index)=>{
    const labels=index<2?['xvii','D:xviii','E:xix']:index===2?['十一','D—十二','E—十三']:['十一','D—十二','D—十三','E—十四'];
    const expected=index===0?[first,second]:[second,first];
    const w=await d.word();
    const headings=w.blocks.filter(p=>p.outlineLevel===0);
    const observed=await c.until(async()=>{
      const view=await c.evaluate('('+inspect+')()');
      return view.length===labels.length&&view[1]?.paragraphs[0]?.[0]===expected[0]&&view[0].label===labels[0]&&view;
    },label+' physical heading order and start');
    const layout=w.sections[0].pageLayout;
    const agent=await test.read({scope:'section',id:w.sections[0].id,offset:0,limit:5});
    t.log(label,{observed,layout,headings:headings.map(p=>[p.id,p.listMarker]),agent});
    for(const key of ['pageChapterStyle','pageChapterSeparator','pageNumberStart','pageNumberFormat'])
      assert.equal(agent.section.pageLayout[key],layout[key]);
    assert.equal(layout.pageChapterStyle,index<2?1:2);
    assert.equal(layout.pageChapterSeparator,index<2?'colon':'emDash');
    assert.equal(layout.pageNumberStart,index<2?17:11);
    assert.equal(layout.pageNumberFormat,index<2?'lowerRoman':'chineseCounting');
    assert.deepEqual(headings.map(p=>p.id),expected);
    assert.deepEqual(headings.map(p=>p.listMarker.chapterNumber),['D','E']);
    assert.deepEqual(headings.map(p=>p.listMarker.text),['Unit D.','Unit E.']);
    assert.deepEqual(observed.map(p=>p.physical),labels.map((_,i)=>i+1));
    assert.deepEqual(observed.map(p=>p.label),labels);
    assert.deepEqual(observed.map(p=>p.footer),labels);
    for(const row of observed){
      assert.deepEqual(row.header,[['PAGE',row.label],['SECTION','1'],['SECTIONPAGES',String(labels.length)],['NUMPAGES',String(labels.length)]]);
    }
    assert.deepEqual(observed[0].ref,index===0?[labels[2],labels[1]]:[labels[1],labels.at(-1)]);
    assert.deepEqual(observed.slice(1).flatMap(p=>p.paragraphs.filter(row=>expected.includes(row[0])).map(row=>row[0])),expected);
    assert.deepEqual(observed.slice(1).map(p=>p.body),index===3?[undefined,labels[2],labels[3]]:labels.slice(1));
    const pages=await test.pages('chapter-'+label);
    assert.deepEqual(pages.map(p=>p.label),labels);
    await c.shot('chapter-'+label);
  };
  await verify('initial',0);
  await t.edit(()=>test.edit({kind:'word.moveChapter',sourceHeadingId:second,targetHeadingId:first,position:'before'}));
  await verify('moved',1);
  await t.round((name,index)=>verify('order-'+name,index));
  await t.enter(2,'footer',field(2));
  await t.click(floating('页码设置'));
  await d.fill('numberFormat','chineseCounting');await d.fill('numbering','restart');await d.fill('start','11');
  await d.fill('chapterStyle','2');await d.fill('chapterSeparator','emDash');
  await c.shot('chapter-dialog');
  await t.edit(()=>d.submit());
  await t.button('返回正文');
  await verify('formatted',2);
  await t.round((name,index)=>verify('layout-'+name,index),2);
  await t.edit(()=>test.edit({kind:'word.setParagraphFormat',paragraphId:'word:para:581B0012',paragraphFormat:{pageBreakBefore:true}}));
  await verify('continued',3);
  await t.round((name,index)=>verify('reflow-'+name,index),3);
  const {b}=await t.save();
  const xml=strFromU8(b['word/document.xml']);
  assert.match(xml,/w:chapSep="emDash"/u);assert.match(xml,/w:chapStyle="2"/u);assert.match(xml,/w:fmt="chineseCounting"/u);
  assert.ok(xml.indexOf('w:name="ToBeta"')<xml.indexOf('w:name="ToAlpha"'));
  await verify('cold',3);
  const print='.document-reading-controls:not([hidden]) button[aria-label="打印预览"]';
  await t.click(print);
  const printSheets=count=>c.until(async()=>{
    const rows=await c.evaluate("Array.from(document.querySelectorAll('.word-print-sheets .word-print-paper'),p=>[+p.dataset.wordPrintPage,p.dataset.wordPrintLabel,p.querySelector('footer [data-word-page-field=PAGE]')?.textContent])");
    return rows.length===count&&rows;
  },count+' numbered sheets');
  const sheets=await printSheets(4);
  t.log('print',{sheets});
  assert.deepEqual(sheets,[[1,'十一','十一'],[2,'D—十二','D—十二'],[3,'D—十三','D—十三'],[4,'E—十四','E—十四']]);
  await c.shot('chapter-print');
  await c.valueOf('[data-word-print-scope]','range');
  const input='[data-word-print-range]';
  await t.click(input);
  await c.evaluate('document.querySelector("[data-word-print-range]").select()');
  await d.typing('3-4');
  const range=await printSheets(2);
  t.log('print range',{range});assert.deepEqual(range,sheets.slice(2));
  await c.shot('chapter-range');
  c.passed('FL-18','LY-11');
}
