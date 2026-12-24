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
import {referenceResults} from './docx-reference-entry-cases.mjs';
import {book,session} from './check-docx-shape-drawing-desktop.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';

export const samples=['docx-49-reference-handbook.docx',...book];
const body='.document-body .office-page ';
const block=p=>body+'p[data-paragraph="'+p.id+'"]';
const form='.form-popover form ';
const control=label=>form+'[aria-label="'+label+'"]';
const apply=form+'button[type=submit]';
const menu=label=>'.menu [role=menuitem][aria-label^="'+label+'"]';
const reference='.document-ribbon:not([hidden]) [data-office-tab=reference]';

export async function checkIndexStories(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,empty=key==='indexUnavailable';
  const {d,t,wait,history,note}=await session(c,key,empty?book[0]:samples[0]);
  const read=async()=>{
    const body=(await t.read({scope:'body',limit:80})).items;
    const fields=(await t.read({scope:'fields',limit:100})).items;
    return {body,...(key==='authorityTables'?{fields}:{}),entries:fields.filter(f=>/^XE /u.test(f.instruction)),indexes:fields.filter(f=>/^INDEX(?:\s|$)/u.test(f.instruction))};
  };
  const original=await read();
  let current=original,depth=(await d.status()).cursor;
  const step=async(tag,run)=>{
    const previous=current;
    await run();await wait(depth+1);await d.idle();
    current=await read();note(tag,current);await t.pages(tag);await c.shot(tag);
    await history('撤销',depth);assert.deepEqual(await read(),previous);
    await history('重做',++depth);assert.deepEqual(await read(),current);
    return current;
  };
  const select=async(b,start,end=start)=>{
    const p=block(b);
    await d.observe(p);await d.node(p,'n.scrollIntoView({block:"center",behavior:"instant"})');
    await d.idle();await d.clickGlyph(p,1);
    const value=await d.select(p,p,start,end);await d.idle();return value;
  };
  const mark=async(b,term,all=false)=>{
    const start=b.preview.indexOf(term);assert.ok(start>=0);
    assert.equal(await select(b,start,start+term.length),term);
    await d.command('标记索引条目');await d.observe(control('主条目'));
    assert.equal(await d.node(control('主条目'),'n.value'),term);
    if(all)await d.change(control('标记范围'),'all');else await d.change(control('子条目'),'Rules');
    await d.click(apply);
  };
  const insert=async(runIn=false)=>{
    const target=original.body[empty?1:20];
    await select(target,target.length);await d.command('插入索引');
    await d.observe(control('子条目布局'));
    if(runIn)await d.change(control('子条目布局'),'runIn');
    await d.click(apply);
  };
  const reopen=async()=>{
    await t.pages('live');await t.reopen();await t.pages('reopened');
    const result=await read();
    assert.deepEqual(result,current);note('reopened',result);await c.shot('reopened');
  };
  if(key==='authorityTables'){
    await step('duplicate',async()=>{
      const b=original.body[1],start=b.preview.indexOf('inspection');
      assert.ok(start>=0);
      await select(b,start,start+'inspection'.length);
      await d.command('标记索引条目');
      await d.change(control('主条目'),'Inspection');await d.click(apply);
    });
    assert.equal(current.entries.filter(f=>f.instruction==='XE "Inspection"').length,3);
    await step('refresh',()=>d.command('更新所有正文域'));
    const results=current.fields.filter(f=>/^(?:INDEX|TOA|TOC) /u.test(f.instruction));
    assert.deepEqual(results.map(f=>f.result),Object.values(referenceResults));
    await reopen();c.passed('FD-11');return;
  }
  if(empty){
    await d.click(reference);await d.observe('.document-ribbon button[aria-label="更新索引"]:disabled');
    await c.shot('no-index');
    await step('add-index',insert);
    assert.equal(current.indexes.length,1);assert.equal(current.indexes[0].result,'');
    await reopen();c.passed('UI-T229-empty');return;
  }
  if(key==='nativeInsertIndexMarks'||key==='ribbonIndexMarks'){
    await step('mark-single',()=>mark(original.body[14],'Floodgate'));
    assert.ok(current.entries.some(f=>f.instruction.includes('Floodgate:Rules')));
    const before=current.entries.length;
    await step('all-same',()=>mark(original.body[3],'inspection',true));
    assert.ok(current.entries.length>before+1);assert.deepEqual(current.body,original.body);
    const code=body+'[data-word-field-code]';
    await d.command('显示索引标记');await d.observe(code);
    const visible=await c.evaluate(`Array.from(document.querySelectorAll('${code}'),n=>n.innerText)`);
    assert.equal(visible.length,current.entries.length);assert.ok(visible.every(s=>s.includes('XE ')));
    note('visible',{visible});await c.shot('show');
    const preview=async()=>{
      const sheets='dialog.word-print-preview[open] .word-print-sheets';await d.observe(sheets+' .word-print-paper');
      const value=await d.node(sheets,'n.textContent');
      assert.ok(value.includes('Floodgate protocols')&&!value.includes('Floodgate:Rules')&&!value.includes('XE "'));
      assert.equal(await d.node(sheets+' [data-word-field-code]','!!n'),false);
      await c.shot('printed');await d.press('Escape','Escape',27);await d.idle();
    };
    if(key==='nativeInsertIndexMarks')await runNativeMenu(c,key,async(_press,_rows,send)=>{
      await send('文件/打印预览');await preview();
    });
    else{
      await d.click('.office-file-menu');
      await d.click('[role=menuitem][aria-label="打印预览"]');await preview();
    }
    await d.command('显示索引标记');await c.until(()=>d.node(code,'!n'),'hide XE');
    assert.equal((await d.status()).cursor,depth);await reopen();c.passed('UI-T227');return;
  }
  const locate=async n=>{
    await d.command('定位索引');await d.click(menu('索引 '+(n+1)));
    const target=current.body.find(b=>b.id===current.indexes[n].paragraphId);
    await d.observe(block(target)+'.office-active-object');
  };
  await step('second-index',()=>insert(true));assert.equal(current.indexes.length,2);
  await step('new-marker',()=>mark(original.body[14],'Floodgate'));
  for(let n=0;n<2;n++){
    const before=current;
    await locate(n);
    await step('update-'+n,()=>d.command('更新索引'));
    const updated=current.indexes[n];
    assert.ok(updated.result.includes('Rules')&&updated.result.includes('Inspection'));
    assert.equal(current.indexes[1-n].result,before.indexes[1-n].result);
    assert.ok(updated.result.indexOf('\nFloodgate')<updated.result.indexOf('\nInspection'));
    assert.ok(updated.result.includes(n?'Inspection, 1, 2':'Inspection • 1, 2'));
    await locate(n);
    await d.command('更新索引');await d.idle();await d.idle();
    const next=await read();assert.deepEqual(next,current);
    note('idempotent-'+n,{fields:next.indexes,cursor:(await d.status()).cursor});
    depth=(await d.status()).cursor;
  }
  await reopen();c.passed('UI-T229');
}
