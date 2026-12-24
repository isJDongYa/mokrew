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
import {copyFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {tool,owner,stage,page,reader,action} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-core-mokrew-k106-reading-order-20261214-1c86.pdf';
export const pdfCoreReadingFixtures=[file];
export async function checkPdfCoreReadingDesktop(ctx) {
  const {openOffice,resize,activeDocument,evaluate,ui,valueOf,hit,until,shot,host,project,saveDocument,reopenSavedOffice,
    savedChecklistSamples,workspace,firstChat}=ctx;
  await resize(1610,1010);
  await owner(ctx);
  await openOffice(file,page(1));
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const read=async(n,scope='text',options={})=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{page:n,scope,...options}})).content.items;
  const layer=n=>stage(n)+' .pdf-text';
  const visible=(n,word)=>evaluate(`[...document.querySelectorAll(${JSON.stringify(layer(n)+' span')})].some(s=>s.textContent===${JSON.stringify(word)})`);
  const go=async(n,word)=>{
    await valueOf(reader+' input[type=number]',String(n));
    await until(()=>visible(n,word),'paint '+word+' on page '+n);
  };
  async function copy(n,begin,last){
    const copied=await until(()=>evaluate(`(()=>{
      const root=${ui(layer(n))};
      if(!root) return;
      const spans=[...root.querySelectorAll('span')];
      const at=text=>spans.find(s=>s.textContent===text)?.firstChild;
      const a=at(${JSON.stringify(begin)}),b=at(${JSON.stringify(last)});
      if(!a||!b)return;
      const selection=getSelection(),range=document.createRange();
      range.setStart(a,0);range.setEnd(b,b.textContent.length);
      selection.removeAllRanges();selection.addRange(range);
      const clipboardData=new DataTransfer();
      const e=new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData});
      root.dispatchEvent(e);
      const result={text:clipboardData.getData('text/plain'),handled:e.defaultPrevented};
      selection.removeAllRanges();
      return result;
    })()`),'select and copy the live text layer on page '+n);
    assert.equal(copied.handled,true,JSON.stringify(copied));
    return copied.text;
  }
  await hit('fit the article page',reader+' '+action('适应整页'));
  const data={};
  async function verify(label){
    await go(1,'王明');
    const native=await read(1);
    const expected=['ANNUAL SERVICE REPORT FOR ALL DIVISIONS','Left 1','Left 2','Left 3','Right 1','Right 2','Right 3',
      'Note 1','Note 2','Note 3','王明','[1] Audited amounts'];
    assert.deepEqual(native.map(r=>r.text),expected);
    const one=await copy(1,expected[0],expected.at(-1));
    assert.equal(one,expected.join('\n'));
    await shot('pdf-reading-columns-'+label);
    await go(3,'Net fee');
    const three=await copy(3,'INVOICE','Net fee');
    assert.equal(three,'INVOICE\nNet fee');
    assert.deepEqual((await read(3,'text',{order:'geometry'})).map(r=>r.text),['Net fee','INVOICE']);
    assert.deepEqual((await read(3,'text',{order:'drawing'})).map(r=>r.text),['Net fee','STAMP','INVOICE']);
    await go(4,'TOP');
    const items=await read(4,'paragraphs');
    const four=await copy(4,'TOP','ORPHAN');
    assert.equal(four,'TOP\nTWIN\nBOTTOM\nORPHAN');
    assert.equal(items[0].readingOrder.reason,'conflicting-tags');
    assert.equal(items[0].readingOrder.issues.length,6);
    assert.ok(items.every(g=>g.readOnly&&g.confidence==='low'));
    await shot('pdf-reading-conflict-'+label);
    data[label]={one,three,four,issues:items[0].readingOrder.issues};
  }
  await verify('original');
  await go(2,'Alpha');
  const prices=await read(2,'paragraphs');
  assert.ok(prices.slice(0,5).every(g=>g.confidence==='low' && g.readOnly));
  await hit('enter the editor',action('编辑')+'.document-mode');
  await until(async()=>(await status()).mode==='edit','edit the live AST');
  const target=(await read(2)).find(i=>i.text==='Alpha').editTarget;
  const text='Alpha beta\nGamma\n\nDelta';
  await tool(ctx,'document_edit',{id,revision:(await status()).revision,
    edit:{operation:'setTextBlockGeometry',pageNumber:2,target,text,width:51,height:160,dy:-90}});
  await until(()=>visible(2,'Delta'),'project the authored paragraphs');
  for(const direction of ['undo','redo']){
    await host.runtime.dispatch('document.command',{id,workspace:workspace.id,session:firstChat.id,direction});
    await until(async()=>await visible(2,direction==='undo'?'Alpha':'Delta'),'paint '+direction+' of the paragraph edit');
  }
  await hit('copy the unsaved candidate',action('只读')+'.document-mode');
  await until(async()=>(await status()).mode==='read' && await visible(2,'Delta'),'show accepted paragraph breaks');
  data.draft=await copy(2,'Alpha ','Delta');
  assert.equal(data.draft,text);
  await shot('pdf-reading-paragraphs');
  await hit('save the native edit',action('编辑')+'.document-mode');
  await until(async()=>(await status()).mode==='edit','save the current edit');
  await saveDocument();
  if(savedChecklistSamples)copyFileSync(join(project,file),join(savedChecklistSamples,'saved.pdf'));
  await reopenSavedOffice(file,page(1));
  await verify('reopened');
  await go(2,'Delta');
  data.saved=await copy(2,'Alpha ','Delta');
  assert.equal(data.saved,text);
  const group=(await read(2,'paragraphs')).find(g=>g.text===text);
  assert.deepEqual(group.boundaries.map(b=>b.offset),[6,10,16]);
  writeFileSync(join(savedChecklistSamples??project,'reading.json'),JSON.stringify({...data,group}));
  console.log('PDF-K-104/105/106/109 verified desktop selection and copy against order and paragraph projections');
}
