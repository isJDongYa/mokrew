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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import samples from './pdf-checks/support/public.json' with {type:'json'};
import {tool,owner,page,reader} from './check-pdf-core-metrics-desktop.mjs';

const names=group=>samples.filter(entry=>entry.group===group).map(entry=>entry.name);
export const pdfCorePublicFixtures=names('public');
export const pdfCorePublicHoldoutFixtures=names('holdout');
export const checkPdfCorePublicDesktop=ctx=>verify(ctx,'public');
export const checkPdfCorePublicHoldoutDesktop=ctx=>verify(ctx,'holdout');

async function verify(ctx,group){
  const {openOffice,resize,activeDocument,evaluate,ui,valueOf,until,shot,toggleMax,project,savedChecklistSamples}=ctx;
  await resize(1610,1010);
  await owner(ctx);
  const results=[];
  const digest=name=>createHash('sha256').update(readFileSync(join(project,name))).digest('hex');
  const screenshot=async(key,n,blank=false)=>{
    const visible=await until(()=>evaluate(`(()=>{
      const c=${ui(page(n))};
      if(!c||c.width<50||c.height<50||c.getBoundingClientRect().width<50)return;
      const rect=c.getBoundingClientRect();
      if(rect.bottom<50||rect.top>innerHeight-35)return;
      const b=document.createElement('canvas');
      b.width=192;b.height=192;
      const g=b.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,192,192);g.drawImage(c,0,0,192,192);
      const data=g.getImageData(0,0,192,192).data;
      let dark=0;
      for(let i=0;i<data.length;i+=4)if(data[i]+data[i+1]+data[i+2]<740)dark++;
      if(!c.closest('[data-pdf-revision]'))return;
      if(${blank}?dark===0:dark>8)return {n:${n},width:c.width,height:c.height,dark};
    })()`),'paint '+key+' page '+n,45000);
    await shot('pdf-'+group+'-'+key+'-'+n);
    return visible;
  };
  for(const {name,key,expected,sha256} of samples.filter(entry=>entry.group===group)){
    assert.equal(digest(name),sha256);
    if(results.length)await toggleMax(false);
    await openOffice(name,page(1));
    const id=await activeDocument();
    const query=async pdf=>(await tool(ctx,'document_read',{id,pdf})).content;
    const first=await screenshot(key,1);
    const {pageCount,syntax,documentId,revision}=await query({scope:'overview',limit:1});
    assert.equal(pageCount,expected.pages);
    assert.equal(syntax.revisionCount,expected.versionCount);
    const size=await query({scope:'page',page:1});
    assert.ok(Math.abs(size.width-expected.width)<.1&&Math.abs(size.height-expected.height)<.1);
    const item={name,sha256,first,documentId,revision,pageCount,revisions:syntax.revisionCount};
    if(pageCount>1){
      const blank=key==='lease';
      if(blank){
        assert.equal(pageCount,21);
        await valueOf(reader+' input[type=number]',String(pageCount-1));
        item.penultimate=await screenshot(key,pageCount-1);
      }
      await valueOf(reader+' input[type=number]',String(pageCount));
      item.last=await screenshot(key,pageCount,blank);
      if(blank)assert.equal((await query({scope:'text',page:pageCount})).items.length,0);
      const last=await query({scope:'page',page:pageCount});
      assert.equal(last.page,pageCount);
      assert.equal(last.documentId,documentId);
      assert.equal(last.revision,revision);
    }
    assert.equal(digest(name),sha256);
    results.push(item);
    writeFileSync(join(savedChecklistSamples??project,'desktop-public.json'),JSON.stringify(results,null,2));
    console.log('PDF-K-222 file tree',key,first.dark,item.last?.dark??'-',pageCount,syntax.revisionCount);
  }
  assert.equal(results.length,group==='public'?8:4);
  for(const {name,sha256} of results)assert.equal(digest(name),sha256);
}
