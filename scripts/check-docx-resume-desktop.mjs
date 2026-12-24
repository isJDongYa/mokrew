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
import { join } from 'node:path';
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { probe } from './check-docx-page-geometry-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const resumeFiles=['arch07-round2-4276a040387b.docx'];
const hash=b=>createHash('sha256').update(b).digest('hex');
const paper='.document-body .office-page[data-document-page]';

async function inspect(ctx,kind){
  const {evaluate,until,tree,project,shot,activeDocument,host,hit}=ctx;
  const [name]=resumeFiles;
  const test=probe(ctx,name);
  const d=localDocxDriver(ctx);
  const digest=()=>hash(readFileSync(join(project,name)));
  const output={name,source:digest(),build:hash(readFileSync(join(tree,'tree-lock.json'))),events:[]};
  await test.open();
  const first=await activeDocument();
  const table=kind==='tables';
  const id=table?'word:para:E0000150':'word:para:E0000002';
  const selector=paper+' p[data-paragraph="'+id+'"]';
  const metrics=async(label,value)=>{
    await until(()=>evaluate('document.querySelector('+JSON.stringify(selector)+')?.textContent==='+JSON.stringify(value)),
      'paint '+label);
    await evaluate('document.fonts.ready.then(()=>new Promise(done=>requestAnimationFrame(()=>done(true))))');
    const data=await evaluate(`(()=>{
      const pages=[...document.querySelectorAll('${paper}')],rows=[],paragraphs=[];
      for(const page of pages){
        const bounds=page.getBoundingClientRect();
        const relative=e=>{const r=e.getBoundingClientRect();return [r.x-bounds.x,r.y-bounds.y,r.width,r.height].map(v=>Math.round(v*100)/100)};
        for(const row of page.querySelectorAll('tr[data-word-row]'))rows.push({
          row:row.dataset.wordRow,index:page.dataset.documentPage,box:relative(row),text:row.innerText});
        for(const p of page.querySelectorAll('p[data-paragraph]'))paragraphs.push({
          id:p.dataset.paragraph,start:p.dataset.wordFragmentStart,index:page.dataset.documentPage,box:relative(p)});
      }
      return {count:pages.length,stats:JSON.parse(pages[0].dataset.wordReflow||'null'),rows,paragraphs};
    })()`);
    const {revision,cursor,dirty}=await d.status();
    const input=await test.read({scope:'paragraph',id,limit:500});
    assert.equal(input.text,value);
    assert.equal(data.rows.length,90);
    console.log(label,cursor,JSON.stringify(data.stats?.rows),JSON.stringify(data.stats?.dependencies?.slice(0,2)),data.rows.length);
    output.events.push({label,value,revision,cursor,dirty,digest:digest(),...data});test.report(kind,output);
    return {input,...data};
  };
  const read=()=>test.read({scope:'paragraph',id,limit:500});
  const initial=await read();
  const original=initial.text;
  if(table)assert.equal(original,'15 / 05');
  const before=await metrics('initial',original);
  await evaluate('document.querySelector('+JSON.stringify(selector)+').scrollIntoView({block:"center"})');
  await d.clickGlyph(selector,original.length);
  await until(async()=>{const p=await d.cursor();return p?.id===id&&p?.offset===original.length},'select end of target');
  await d.typing('7');
  const edited=original+'7';
  const check=(live)=>{
    if(table){
      assert.deepEqual(live.stats.rows,{measured:3,reused:87,split:0});
      for(let i=0;i<90;i++)if(i!==43)assert.deepEqual(live.rows[i],before.rows[i]);
    }else{
      const chain=live.stats.dependencies.find(e=>e.source==='anchor/'+id);
      assert.equal(chain?.start,'anchor/word:para:E0000001');
      assert.equal(chain.length,2);
      assert.equal(live.stats.firstAffected,1);
    }
  };
  const live=await metrics('manual',edited);
  check(live);
  await shot(kind+'-edited');
  for(const [label,action,expected]of [['undo','撤销',original],['redo','重做',edited],['base','撤销',original]]){
    await d.history(action);const r=await metrics(label,expected);
    assert.deepEqual(r.rows,expected===original?before.rows:live.rows);
  }
  const current=await read();
  await test.edit({kind:'word.editTextSelection',paragraphId:id,nodeRef:current.nodeRef,startOffset:original.length,
    endOffset:original.length,text:'7'});
  const other=await metrics('agent',edited);
  check(other);
  assert.deepEqual(other.rows,live.rows);
  assert.deepEqual(other.paragraphs,live.paragraphs);
  await d.history('撤销');await metrics('agent-undo',original);
  await d.history('重做');await metrics('agent-redo',edited);
  assert.equal(digest(),output.source);
  await test.reopen();
  assert.notEqual(first,await activeDocument());
  if((await d.status()).mode!=='edit')await hit('reopen editable paper','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('!!document.querySelector(".document-body[data-word-paper-editor] p[data-paragraph]")'),'mount saved paper');
  const cold=await metrics('reopen',edited);
  assert.deepEqual(cold.rows,live.rows);
  assert.deepEqual(cold.paragraphs,live.paragraphs);
  assert.notEqual(digest(),output.source);
  await test.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:original.length,endOffset:edited.length,text:''});
  const reset=await metrics('continued',original);
  assert.deepEqual(reset.rows,before.rows);
  assert.deepEqual(reset.paragraphs,before.paragraphs);
  await d.history('撤销');await metrics('restore',edited);
}

export async function checkResumeTables(ctx){await inspect(ctx,'tables')}
export async function checkResumeChain(ctx){await inspect(ctx,'chain')}

export const resumeStyleFiles=['docx-18-named-style-inheritance.docx'];
export async function checkResumeStyles(ctx){
  const {evaluate,until,tree,project,shot,activeDocument,hit}=ctx;
  const [name]=resumeStyleFiles;
  const test=probe(ctx,name);
  const d=localDocxDriver(ctx);
  const digest=()=>hash(readFileSync(join(project,name)));
  const output={name,source:digest(),build:hash(readFileSync(join(tree,'tree-lock.json'))),events:[]};
  test.prepare(xml=>xml.replace('<w:t>Sibling transfer',
    '<w:rPr><w:sz w:val="28"/><w:szCs w:val="22"/></w:rPr><w:t>Sibling transfer'));
  output.control=digest();
  assert.notEqual(output.control,output.source);
  await test.open();
  const first=await activeDocument();
  const ids=['word:para:E0000004','word:para:E0000005','word:para:E0000006'];
  const stage=async(label,sizes,source)=>{
    const result=await until(async()=>{
      const ast=await Promise.all(ids.map(id=>test.read({scope:'paragraph',id,limit:400,explainFormat:true})));
      const rows=await evaluate(`(() => {
        const ids=${JSON.stringify(ids)};
        const rows=ids.map(pid=>{
          const p=document.querySelector('.document-body .office-page p[data-paragraph="'+pid+'"] .word-run');
          return p&&{size:parseFloat(getComputedStyle(p).fontSize)*.75,text:p.textContent};
        });
        return {rows,report:JSON.parse(document.querySelector('${paper}').dataset.wordReflow||'null')};
      })()`);
      if(rows.report && rows.rows.every((r,i)=>r && Math.abs(r.size-sizes[i])<.02 && ast[i].runs[0].fontSize===sizes[i]))
        return {...rows,runs:ast.map(p=>p.runs[0])};
    },'read same effective formatting '+label);
    const {cursor,revision}=await d.status();
    console.log(label,result.rows.map(r=>r.size),result.report?.measuredKeys);
    assert.equal(result.runs[1].formatSources.fontSize,source);
    assert.equal(result.runs[0].formatSources.fontSize,'paragraphStyle');
    output.events.push({label,cursor,revision,...result});test.report('style',output);
    return result;
  };
  const original=[14,14,11],override=[19,14,11],cleared=[19,19,11];
  await stage('initial',original,'direct');
  await test.edit({kind:'word.updateStyle',styleId:'MeasurementBase',runFormat:{fontSize:19}});
  const update=await stage('style',override,'direct');
  assert.ok(update.report.measuredKeys.some(k=>k.endsWith(ids[0])));
  assert.ok(update.report.measuredKeys.every(k=>!k.endsWith(ids[1])&&!k.endsWith(ids[2])));
  await d.history('撤销');await stage('undo-style',original,'direct');
  await d.history('重做');await stage('redo-style',override,'direct');
  await hit('open formatting','.document-ribbon [role=tab][aria-label="开始"]');
  const sel=paper+' p[data-paragraph="'+ids[1]+'"]';
  await d.clickGlyph(sel,2);
  await evaluate(`(()=>{const p=document.querySelector('${sel}'),r=p.querySelector('.word-run').firstChild;
    const range=new Range();range.selectNodeContents(r);const s=getSelection();s.removeAllRanges();s.addRange(range);
    p.dispatchEvent(new PointerEvent('pointerup',{bubbles:true}));})()`);
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const selection=await evaluate(`({value:getSelection().toString(),sizes:[...document.querySelectorAll('input[aria-label="字号"]')].map(t=>t.value)})`);
  console.log('selection',selection);
  assert.equal(selection.value,'Sibling transfer entry starts a separate record.');
  await hit('open character effects','button[aria-label="文字效果"]:not(:disabled)');
  await hit('clear direct formatting','[role=menuitem][aria-label="清除文字格式"]');
  await stage('clear',cleared,'paragraphStyle');
  await shot('style-inheritance');
  await d.history('撤销');await stage('undo-clear',override,'direct');
  await d.history('重做');await stage('redo-clear',cleared,'paragraphStyle');
  assert.equal(digest(),output.control);
  await test.reopen();
  assert.notEqual(first,await activeDocument());
  await stage('reopen',cleared,'paragraphStyle');
  if((await d.status()).mode!=='edit')await hit('edit saved style','button.document-mode[aria-label="编辑"]');
  await test.edit({kind:'word.updateStyle',styleId:'MeasurementBase',runFormat:{fontSize:16}});
  await stage('next',[16,16,11],'paragraphStyle');
  await d.history('撤销');await stage('restore',cleared,'paragraphStyle');
}
