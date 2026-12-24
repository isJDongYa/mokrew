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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const releaseFiles=['docx-32-river-gate-asset-register.docx'];
const shell=n=>'.document-body .office-page[data-document-page="'+n+'"]';
export async function checkReleasePage(ctx) {
  const {evaluate,openOffice,until,tree,shot,project,valueOf,mouseClick,passed}=ctx;
  const [name]=releaseFiles,copy=assertTestCopy(project,name),d=localDocxDriver(ctx),t=probe(ctx,name);
  const record={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:copy.hash,input:copy.check(),events:[]};
  const report=()=>t.report('released',record);
  const id='word:para:32A00001',heading=shell(1)+' p[data-paragraph="'+id+'"]';
  const first=JSON.stringify(shell(1));
  const ready=n=>until(()=>evaluate('Boolean(document.querySelector('+JSON.stringify(shell(n)+'[data-word-page-assets=ready] img')+')?.naturalWidth)'),'live assets '+n);
  await evaluate(`(()=>{
    const release=URL.revokeObjectURL;
    window.releasedUrls=[];
    URL.revokeObjectURL=function(url){window.releasedUrls.push(url);return release.call(this,url)};
  })()`);
  await openOffice(name,shell(123));
  const text=(await t.read({scope:'paragraph',id})).text;
  const check=async(label,expected)=>{
    await ready(1);
    await d.expect(heading,expected);
    const current=await until(async()=>{
      try{
        const page=await t.read({scope:'page',page:1,limit:100});
        return page.items.find(i=>i.paragraphId===id)?.text===expected&&page;
      }catch(e){if(!/页面|布局|分页|排版/u.test(e.message))throw e}
    },label+' published paper');
    const {revision,cursor,dirty}=await d.status();
    const view=await evaluate(`(()=>{
      const p=document.querySelector(${JSON.stringify(heading)}),root=p.closest('.office-page');
      const img=root.querySelector('img[data-word-page-image]');
      const old=window.firstSheet;
      const row={oldNode:old?.p===p,oldImage:old?.img===img,resource:img?.dataset.wordPageImage,
        sameUrl:old?.url===img?.src,retired:old?window.releasedUrls.includes(old.url):false,
        oldConnected:old?.p.isConnected??false,handlers:old?.hits,text:p.textContent};
      p.dispatchEvent(new Event('probe-retirement'));
      if(old)row.handlers=old.hits;
      const live=window.firstSheet={p,img,url:img.src,hits:0};
      p.addEventListener('probe-retirement',()=>live.hits++);
      return row;
    })()`);
    record.events.push({label,revision,cursor,dirty,view,layout:current.layoutId,metrics:current.metrics});
    report();
    assert.equal(view.text,expected);
    assert.ok(!view.oldNode&&!view.oldImage&&!view.sameUrl&&!view.oldConnected);
    if(label!=='initial'){
      assert.equal(view.retired,true);
      assert.equal(view.handlers,0);
      assert.equal(view.resource,record.events[0].view.resource);
    }
    return current;
  };
  const initial=await check('initial',text);
  await shot('first-mounted');
  await evaluate(`(()=>{const root=document.querySelector('.document-body');root.scrollTop=root.scrollHeight})()`);
  await ready(123);
  const detached=await evaluate(`(()=>{
    const first=document.querySelector(${first}),entry=window.firstSheet;
    return {evicted:first.hasAttribute('data-word-page-released'),markup:first.childNodes.length,
      connected:entry.p.isConnected,oldText:entry.p.textContent,image:entry.img.hasAttribute('src'),
      revoked:releasedUrls.includes(entry.url)};
  })()`);
  record.detached=detached;
  report();
  assert.deepEqual(detached,{evicted:true,markup:0,connected:false,oldText:'',image:false,revoked:true});
  await shot('first-evicted');
  await valueOf('.page-controls input[type="number"]','1');
  const returned=await check('mounted',text);
  assert.deepEqual(returned.metrics,initial.metrics);
  assert.deepEqual(returned.items,initial.items);
  await shot('recovered');
  const edit='button.document-mode[aria-label="编辑"]';
  await mouseClick(edit);
  await d.observe('[data-word-paper-editor]');
  const prefix='A1 ';
  await t.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:0,text:prefix});
  await d.expect(heading,prefix+text);
  await d.history('撤销');await d.expect(heading,text);
  await d.history('重做');await d.expect(heading,prefix+text);
  await t.reopen();
  record.saved=copy.check();report();
  assert.notEqual(record.saved,record.source);
  await check('cold',prefix+text);
  await mouseClick(edit);
  await d.observe('[data-word-paper-editor]');
  await d.clickGlyph(heading,prefix.length);
  const cursor=await d.cursor();
  record.cursor=cursor;report();
  assert.equal(cursor.id,id);
  assert.equal(cursor.offset,prefix.length);
  await shot('later-revision');
  passed('DOCX-07-PG-15');
}
