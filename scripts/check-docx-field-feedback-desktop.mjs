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
// Stall one real layout response and change only the hidden measurement
// surface on alternating passes. No command, return payload or AST is mocked.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8,unzipSync } from 'fflate';
import { fieldPaginationFixtures, firstHeading } from './docx-field-pagination-cases.mjs';
import { probe } from './check-docx-page-geometry-desktop.mjs';
import { assertTestCopy } from './check-docx-t021-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
export { fieldPaginationFixtures };

function intercept() {
  const original=window.fetch,rounds=[],notices=[];
  const style=document.createElement('style');
  document.head.append(style);
  const watch=new MutationObserver(()=>{
    const box=document.querySelector('#notice');
    const form=document.querySelector('.form-popover [role=alert]');
    for(const el of [box,form])if(el?.textContent&&el.getClientRects().length&&notices.at(-1)!==el.textContent)notices.push(el.textContent);
  });
  watch.observe(document.body,{subtree:true,childList:true,characterData:true,attributes:true});
  const state=window.fieldProbe={rounds,notices,mode:'cycle'};
  window.fetch=async function(url,options){
    if(url!=='/api/action'||typeof options?.body!=='string')return original.call(this,url,options);
    const {action,args}=JSON.parse(options.body);
    if(action!=='document.preview'||args.view!=='word-field-layout')return original.call(this,url,options);
    const {kind,tableId,pagination}=args.command;
    const {mode}=state;
    const pass={mode,kind,tableId,count:pagination.count,fields:pagination.fields,head:pagination.paragraphs['word:para:E0000006']};
    rounds.push(pass);
    const response=await original.call(this,url,options);
    pass.status=response.status;
    if(mode==='cycle'&&rounds.length%2)style.textContent='.office-print-measure p[data-paragraph]{ min-height:110px!important; }';
    else style.textContent='';
    if(mode==='hold')await new Promise(resolve=>state.release=resolve);
    pass.returned=true;
    return response;
  };
  state.restore=()=>{state.release?.();window.fetch=original;style.remove();watch.disconnect()};
}

export async function checkWordFieldFeedback(context){
  const {project,tree,hit,ui,shot,until,evaluate,valueOf,passed}=context;
  const [name]=fieldPaginationFixtures;
  const copy=assertTestCopy(project,name),test=probe(context,name);
  const d=localDocxDriver(context);
  const report={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:copy.hash,stages:[]};
  const button=label=>'.document-ribbon button[aria-label="'+label+'"]:not(:disabled)';
  const old='Previous commissioning contents';
  const state=async label=>{
    const {sections,contentsTables,blocks,fields}=await d.word();
    const {revision,cursor,dirty}=await d.status();
    const row={label,revision,cursor,dirty,disk:copy.check(),sections:sections.length,old:blocks.some(b=>b.text===old),
      toc:contentsTables[0].id,fields:fields.map(f=>({id:f.id,instruction:f.instruction,result:f.result,paragraphId:f.paragraphId}))};
    report.stages.push(row);
    await record();return row;
  };
  const record=async()=>{
    Object.assign(report,await evaluate('({rounds:fieldProbe.rounds,notices:fieldProbe.notices})'));
    test.report('feedback',report);
  };
  const update=async mode=>{
    await evaluate('fieldProbe.mode='+JSON.stringify(mode));
    await hit('references','[role=tab][aria-label="引用"]');
    await hit('recalculate native contents',button('更新目录'));
    const selector='.form-popover [aria-label="更新范围"]';
    await until(()=>evaluate('Boolean('+ui(selector)+')'),'scope selector');
    await valueOf(selector,'all');
    await evaluate(ui('.form-popover form')+'.requestSubmit()');
  };
  const expectNotice=async(text)=>{
    await until(()=>evaluate('fieldProbe.notices.find(v=>v.includes('+JSON.stringify(text)+'))'),text)
      .catch(async e=>{await record();console.log('notices',report.notices,report.rounds);throw e});
  };
  const close=async()=>{
    if(await evaluate('Boolean('+ui('.form-popover')+')'))await d.press('Escape');
    await context.waitForForm();
  };
  const rows=async label=>{
    await until(()=>evaluate('!document.querySelector(".document-body").textContent.includes("'+old+'")'),'repaint contents '+label);
    const doc=await d.word(),pages=await test.pages('field-'+label);
    const heads=doc.blocks.filter(b=>b.outlineLevel===0);
    assert.equal(heads.length,20);
    const data=heads.map(h=>{
      const pos=pages.find(p=>p.items.some(i=>i.paragraphId===h.id));
      const row=doc.blocks.find(b=>b.text?.startsWith(h.text+'\t'));
      assert.equal(row?.text,h.text+'\t'+pos.label);
      return [h.text,pos.physical,pos.label];
    });
    report[label]=data;return data;
  };
  await test.open();
  await evaluate('('+intercept.toString()+')()');
  try{
    const base=await state('base');
    assert.ok(base.old&&base.sections===1&&!base.dirty);
    await update('cycle');
    await expectNotice('循环');
    const cycle=await state('cycle');
    assert.deepEqual(cycle,{...base,label:'cycle'});
    assert.equal(report.rounds.length,4);
    assert.equal(report.rounds[1].count,report.rounds[3].count);
    assert.notEqual(report.rounds[1].count,report.rounds[2].count);
    assert.ok(report.rounds.every(r=>r.kind==='word.updateHeadingContents'&&r.tableId===base.toc&&r.returned));
    const source=base.fields.find(f=>f.paragraphId===base.toc.split('word:contents:')[1]&&/^TOC /u.test(f.instruction));
    assert.ok(source&&report.notices.some(message=>message.includes(source.id)&&message.includes(base.toc)));
    await shot('cycle-not-committed');
    await close();
    await update('hold');
    await until(()=>evaluate('Boolean(fieldProbe.release)'),'hold in-flight layout response');
    await test.edit({kind:'word.insertSectionBreak',afterParagraphId:'word:para:E0000001',sectionStart:'nextPage'});
    await until(()=>evaluate('new Set(Array.from(document.querySelectorAll(".document-body [data-word-section]"),el=>el.dataset.wordSection)).size>=2'),'independent section projection');
    const inserted=await state('section');
    assert.ok(inserted.old&&inserted.sections===2&&inserted.cursor===base.cursor+1);
    await evaluate('fieldProbe.release()');
    await expectNotice('文档已更改');
    const late=await state('stale');
    assert.deepEqual(late,{...inserted,label:'stale'});
    assert.equal(report.rounds.filter(r=>r.mode==='hold').length,1);
    await shot('stale-not-committed');
    await close();
    await d.history('撤销');
    assert.equal((await state('undo-section')).sections,1);
    await d.history('重做');
    assert.equal((await state('redo-section')).sections,2);
    await update('retry');
    await context.waitForForm();
    await until(async()=>(await d.word()).blocks.some(b=>b.text?.startsWith(firstHeading+'\t')),'updated first heading');
    const fresh=await state('retry');
    assert.equal(fresh.cursor,inserted.cursor+1);
    assert.ok(!fresh.old&&fresh.sections===2&&fresh.disk===base.disk);
    const live=await rows('current');
    await d.history('撤销');
    assert.ok((await state('undo-toc')).old);
    await d.history('重做');
    assert.deepEqual(await rows('redone'),live);
    assert.equal((await state('redo-toc')).cursor,fresh.cursor);
    await test.reopen();
    const cold=await state('reopened');
    assert.ok(!cold.dirty&&!cold.old&&cold.sections===2&&cold.disk!==base.disk);
    assert.deepEqual(await rows('reopened'),live);
    const xml=strFromU8(unzipSync(readFileSync(join(project,name)))['word/document.xml']);
    assert.ok(!xml.includes(old)&&xml.includes('PAGEREF _Toc'));
    assert.equal(xml.match(/<w:sectPr(?=\s|>)/gu).length,2);
    await shot('contents-after-retry');
    await record();
  }finally{await evaluate('fieldProbe.restore()')}
  passed('DOCX-07-FD-08','DOCX-07-FD-09');
}
