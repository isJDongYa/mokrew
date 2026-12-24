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
import { sample } from './check-docx-paragraph-geometry-desktop.mjs';

export const columnFiles=['docx-04-multilingual-formatting.docx'];
const widths=[130,210];
const sect=(multi)=>'<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="8400" w:h="9600"/>'+
  '<w:pgMar w:left="600" w:right="600" w:top="600" w:bottom="600"/>'+
  (multi?'<w:cols w:num="2" w:space="400" w:equalWidth="0"><w:col w:w="2600" w:space="400"/><w:col w:w="4200"/></w:cols>':'')+'</w:sectPr>';
const para=(i,value,end='')=>'<w:p w14:paraId="79AA'+String(i).padStart(4,'0')+'"><w:pPr><w:snapToGrid w:val="0"/>'+
  '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>'+end+'</w:pPr><w:r><w:t>'+value+'</w:t></w:r></w:p>';
const rows=Array.from({length:12},(_,i)=>'Entry '+(i+1));
function inspect(){
  const sheets=Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'));
  const geometry=sheets.flatMap((page,i)=>Array.from(page.querySelectorAll('.word-section-flow[data-columns="2"]'),band=>({
    page:i+1,section:band.dataset.wordSection,balance:band.dataset.wordBalanced,
    columns:Array.from(band.querySelectorAll(':scope > .word-column'),c=>({width:Math.round(parseFloat(c.style.inlineSize)*.75),
      lines:Array.from(c.querySelectorAll('p'),p=>p.textContent),
      bottom:Math.round(c.lastElementChild?.getBoundingClientRect().bottom??0)})),
  })));
  return {count:sheets.length,geometry,stats:JSON.parse(sheets[0]?.dataset.wordReflow||'null')};
}
export async function checkBalancedColumns(ctx){
  const {test,d,start,capture,reopen}=sample(ctx,columnFiles[0],'columns');
  const {evaluate,until,shot,passed}=ctx;
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+para(0,'Lead',sect(false))+rows.map((value,i)=>para(i+1,value)).join('')+sect(true)+'</w:body>'));
  await start();
  const state=async(label,shared,landscape=false)=>{
    const view=await until(async()=>{
      const m=await evaluate('('+inspect+')()');
      return m.geometry.length===1&&m.geometry[0].page===(shared?1:2)&&m;
    },label+' multi-column section');
    const pages=await test.pages('sections-'+label);
    const band=view.geometry[0];
    await capture(label,{...view,layoutId:pages[0].layoutId,paper:pages.at(-1).paper,items:pages.flatMap(p=>p.items.map(t=>t.text))});
    assert.deepEqual(band.columns.map(c=>c.width),widths);
    assert.equal(band.section,'word:section:1');
    assert.deepEqual(band.columns.flatMap(c=>c.lines),rows);
    if(label!=='base'&&!label.includes('separate')){
      assert.equal(band.balance,'6,12');
      assert.equal(band.columns[0].bottom,band.columns[1].bottom);
      assert.deepEqual(band.columns.map(c=>c.lines),[rows.slice(0,6),rows.slice(6)]);
    }
    assert.deepEqual(pages.flatMap(p=>p.items.map(t=>t.text)),['Lead',...rows]);
    assert.equal(pages.at(-1).paper.width>pages.at(-1).paper.height,landscape);
    await shot('unequal-'+label);
    return {view,layoutId:pages[0].layoutId};
  };
  const base=await state('base',false);
  const layout={kind:'word.setSectionLayout',sectionId:'word:section:1'};
  await test.edit({...layout,sectionStart:'continuous'});
  const shared=await state('shared',true);
  await d.history('撤销');await state('separate',false);
  await d.history('重做');await state('shared-redo',true);
  await test.edit({...layout,pageWidth:480,pageHeight:420,orientation:'landscape'});
  const rotated=await state('landscape',false,true);
  assert.notEqual(rotated.layoutId,shared.layoutId);
  assert.notEqual(base.layoutId,shared.layoutId);
  assert.equal(rotated.view.stats.restored,0);
  assert.ok(rotated.view.stats.invalidatedBy.includes('sections'));
  await d.history('撤销');await state('portrait',true);
  await d.history('重做');await state('landscape-redo',false,true);
  const xml=await reopen();
  assert.match(xml,/w:orient="landscape"/u);assert.match(xml,/w:val="continuous"/u);
  await state('cold',false,true);
  passed('DOCX-07-PG-16');
}
