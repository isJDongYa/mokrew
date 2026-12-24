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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {sourceName,styleCopy,entries,inspectStyle} from './docx-contents-style-copy.mjs';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
export const guide=[sourceName];
const model=w=>JSON.parse(JSON.stringify({sections:w.sections.map(s=>s.pageLayout),
  paragraphs:w.blocks.map(p=>[p.text,p.styleId,p.paragraphFormat?.tabStops,p.runs.map(r=>[r.text,r.href,r.bold,r.italic,r.underline,r.color])])}));
const sha=b=>createHash('sha256').update(b).digest('hex');
export async function updateStyled(c){
  let input;
  const key='contents-styles',d=await layoutRibbonScenario(c,key,sourceName,model,path=>{
    input=styleCopy(readFileSync(path));writeFileSync(path,input);
    writeFileSync(join(c.savedChecklistSamples,key+'-input.docx'),input);
  });
  const table=d.original.contentsTables[0],at='.form-popover ';
  const targets=w=>entries(w).map(p=>{
    const href=p.runs.find(r=>r.href).href.slice(1),mark=w.bookmarks.find(b=>b.name===href);
    return w.blocks.find(b=>b.id===mark.startParagraphId);
  });
  for(const scope of ['pages','all']){
    await d.choose(0,2);
    await d.tab('reference');await d.button('更新目录');
    await d.observe(at+'[aria-label="更新范围"]');
    await c.valueOf(at+'[aria-label="目录"]',table.id);
    await c.valueOf(at+'[aria-label="更新范围"]',scope);
    await c.shot('contents-styled-'+scope+'-dialog');
    const {after:w}=await d.edit(scope,()=>d.click(at+'button[type=submit]'));
    assert.equal(w.contentsTables[0].id,table.id);
    const labels=entries(w).map(e=>e.text);
    const wanted=scope==='pages'?['Tide board instructions (old)\t2','Issue obsolete permit\t3']:
      ['Check the tide board\t2','Record the reading\t2','Issue access permit\t3','Notify shift supervisor\t3'];
    assert.deepEqual(labels,wanted);
    const links=targets(w);
    for(const [i,p] of links.entries()){
      assert.equal((await d.pieces(p))[0].n,Number(labels[i].split('\t')[1]));
      if(scope==='all')assert.equal(p.text,labels[i].split('\t')[0]);
    }
    const cold=await d.cold(scope,scope==='pages');
    const parts=readFileSync(join(c.project,sourceName)),file=key+'-'+scope+'.docx';
    const checked=inspectStyle(parts,scope);
    const result=await c.evaluate('('+function(ids){
      return ids.map(id=>Array.from(document.querySelectorAll('.document-body p[data-paragraph="'+id+'"] .word-run'),r=>{
        const css=getComputedStyle(r);
        return {text:r.textContent,color:css.color,weight:css.fontWeight,font:css.fontStyle,underline:css.textDecorationLine};
      }));
    }+')('+JSON.stringify(entries(cold.w).map(b=>b.id))+')');
    writeFileSync(join(c.savedChecklistSamples,file),parts);
    d.note(scope+'-file',{file,hash:sha(parts),input:sha(input),labels,links:links.map(p=>p.id),result,checked});
    const first=result[0],next=result[scope==='pages'?1:2];
    const title=first.find(r=>r.text.includes(scope==='pages'?'Tide':'Check'));
    assert.equal(title.color,'rgb(144, 52, 102)');assert.equal(title.weight,'700');
    const page=first.find(r=>r.text==='2');
    assert.equal(page.color,'rgb(17, 68, 153)');assert.equal(page.font,'italic');
    assert.equal(next.find(r=>r.text.startsWith('Issue')).color,'rgb(18, 119, 98)');
    assert.match(next.find(r=>r.text.includes(scope==='pages'?'obsolete':'access')).underline,/underline/u);
  }
  d.finish('WC-116');
}
