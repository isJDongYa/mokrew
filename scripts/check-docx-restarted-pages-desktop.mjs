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
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {numberFixtures,probe} from './check-docx-page-geometry-desktop.mjs';

export {numberFixtures};

export async function checkRestartedPages(ctx){
  const {tree,host,activeDocument,project,until,evaluate,shot}=ctx;
  const name=numberFixtures[0],file=join(project,name);
  const digest=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
  const test=probe(ctx,name);
  const report={name,build:digest(join(tree,'tree-lock.json')),original:digest(file),steps:[]};
  const section='<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="8640" w:h="9000"/>'+
    '<w:pgMar w:left="720" w:top="720" w:bottom="720" w:right="720"/><w:pgNumType w:fmt="decimal" w:start="1"/></w:sectPr>';
  const para=(text,props='')=>'<w:p><w:pPr>'+props+'</w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';
  const heading=para('Station 417','<w:pStyle w:val="Heading1"/>');
  const body=heading+para('Northern basin','<w:pageBreakBefore/>'+section)+heading+para('Western basin')+section;
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>'));
  report.input=digest(file);
  await test.open();
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const inspect=async(step,changed)=>{
    const expected=changed?'Station 419':'Station 417';
    await until(()=>evaluate("document.querySelector('.document-body .office-page[data-document-page=\"3\"] p[data-paragraph]')?.textContent.trim()==="+JSON.stringify(expected)),'page 3 '+step);
    const pages=await test.pages(step);
    assert.deepEqual(pages.map(p=>String(p.label)),['1','2','1']);
    const firsts=pages.filter(p=>String(p.label)==='1');
    const pick=async physical=>{
      const p=firsts.find(page=>page.physical===physical);
      const item=p.items[0];
      assert.equal(item.physical,p.physical);
      const para=await test.read({scope:'paragraph',id:item.paragraphId});
      assert.equal(para.text,item.text);
      return {section:p.sectionId,label:p.label,physical:p.physical,id:item.paragraphId,text:para.text};
    };
    const left=await pick(1),right=await pick(3);
    assert.notEqual(left.section,right.section);
    assert.notEqual(left.id,right.id);
    assert.equal(left.text,'Station 417');
    assert.equal(right.text,expected);
    const {revision,cursor,dirty}=await status();
    report.steps.push({step,left,right,revision,cursor,dirty,file:digest(file)});
    test.report('mapping',report);
    return right;
  };
  const right=await inspect('before',false);
  await test.edit({kind:'word.editTextSelection',paragraphId:right.id,startOffset:10,endOffset:11,text:'9'});
  await inspect('changed',true);
  await shot('restarted-second-one');
  await test.history('撤销');
  await inspect('undo',false);
  await test.history('重做');
  await inspect('redo',true);
  assert.equal(digest(file),report.input);
  const prior=await activeDocument();
  await test.reopen();
  assert.notEqual(await activeDocument(),prior);
  await inspect('cold',true);
  assert.equal((await status()).dirty,false);
  await shot('restarted-reopened');
}

export async function checkNumberInvalidation(ctx){
  const {tree,project,until,evaluate,shot,passed}=ctx;
  const [name]=numberFixtures,file=join(project,name);
  const digest=()=>createHash('sha256').update(readFileSync(file)).digest('hex');
  const test=probe(ctx,name);
  const output={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:digest(),events:[]};
  const sect='<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="9000" w:h="7600"/><w:pgMar w:left="720" w:top="720" w:bottom="720" w:right="720"/><w:pgNumType w:fmt="decimal" w:start="1"/></w:sectPr>';
  const p=(text,pr='')=>'<w:p><w:pPr>'+pr+'</w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';
  const body=p('A')+p('First section ends',sect)+Array.from({length:6},(_,i)=>
    p('Opening '+(i+1),i?'<w:pageBreakBefore/>':'')+p('Still paragraph '+(i+1))).join('')+sect;
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>'));
  output.input=digest();
  await test.open();
  const status=async()=>ctx.host.runtime.dispatch('document.status',{id:await ctx.activeDocument()});
  const take=async(label,start)=>{
    const expected=['1',...Array.from({length:6},(_,i)=>String(i+start))];
    await until(()=>evaluate('Array.from(document.querySelectorAll(".document-body [data-document-page]"),p=>p.dataset.pageLabel).join("/")==="'+expected.join('/')+'"'),'display folios '+label);
    const pages=await test.pages('folios-'+label);
    const {revision,cursor,dirty}=await status();
    const stats=await evaluate('JSON.parse(document.querySelector(".document-body [data-document-page]").dataset.wordReflow||"null")');
    const v={label,revision,cursor,dirty,stats,disk:digest(),layoutId:pages[0].layoutId,labels:pages.map(p=>p.label),
      heads:pages.map(p=>p.items[0].paragraphId),pages:pages.map(p=>({section:p.sectionId,items:p.items.map(i=>[i.paragraphId,i.text,i.startOffset,i.endOffset])}))};
    output.events.push(v);
    test.report('folios',output);
    assert.deepEqual(v.labels,expected);
    const first=output.events[0];
    assert.deepEqual(v.heads,first.heads);
    assert.deepEqual(v.pages,first.pages);
    if(!['base','cold'].includes(label)){
      assert.equal(stats.reason,'environment');
      assert.ok(stats.invalidatedBy.includes('sections'));
      for(const key of ['restored','restoredAfter','restoredRows','reused'])assert.equal(stats[key],0,key);
    }
    return v;
  };
  const baseline=await take('base',1);
  const edit=pageNumberStart=>test.edit({kind:'word.setSectionLayout',sectionId:baseline.pages[1].section,pageNumberStart});
  await edit(98);
  const changed=await take('changed',98);
  assert.notEqual(changed.layoutId,baseline.layoutId);
  await shot('folios-new-section');
  await test.history('撤销');
  assert.equal((await take('undo',1)).layoutId,baseline.layoutId);
  await test.history('重做');
  assert.equal((await take('redo',98)).layoutId,changed.layoutId);
  await test.reopen();
  const cold=await take('cold',98);
  assert.ok(cold.disk!==output.input&&!cold.dirty);
  await shot('folios-cold');
  passed('DOCX-07-PG-13');
}
