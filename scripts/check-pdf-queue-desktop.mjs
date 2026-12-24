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
import {writeFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
const file='pdf-07-long-document-search.pdf';
export const pdfCoreQueueFixtures=[file];
export async function checkPdfCoreQueueDesktop({openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,shot,resize,savedChecklistSamples}){
  const source=readFileSync(join(project,file));
  const stage=n=>'.pdf-stage[data-page="'+n+'"]:not([hidden])';
  const reader='.document-reading-controls:not([hidden])';
  const pager=reader+' input[aria-label="页码"]';
  const search=reader+' input[type="search"]';
  await resize(1450,916);
  await openOffice(file,stage(1)+' canvas.pdf-page');
  const id=await activeDocument();
  const state=()=>host.runtime.dispatch('document.status',{id});
  const before=await state();
  await evaluate(`(()=>{
    const original=window.fetch;
    const stats=window.queueProof={requested:[],aborted:[],delivered:[],held:[]};
    const waits=new Map();
    window.releasePdfWork=()=>{for(const resolve of waits.values())resolve();window.fetch=original};
    window.fetch=async(url,options)=>{
      if(url!=='/api/action'||typeof options?.body!=='string')return original(url,options);
      const {action,args}=JSON.parse(options.body);
      if(action!=='document.preview'||args.id!==${JSON.stringify(id)})return original(url,options);
      const key=args.view==='search-matches'?args.query:args.page;
      stats.requested.push(key);
      if(![7,15,25,'Observation log 05'].includes(key)||waits.has(key))return original(url,options);
      const gate=new Promise(resolve=>waits.set(key,resolve));
      options.signal?.addEventListener('abort',()=>stats.aborted.push(key),{once:true});
      const response=await original(url,{...options,signal:undefined});
      const content=await response.clone().text();
      if(!response.ok||!content.includes('Observation log'))throw new Error('No real content for '+key);
      stats.held.push(key);
      await gate;
      stats.delivered.push(key);
      return response;
    };
  })()`);
  const find=async text=>{
    await evaluate(`${ui(search)}.focus();${ui(search)}.select()`);
    await call('Input.insertText',{text});
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  };
  await find('Observation log 05');
  await until(()=>evaluate("window.queueProof.held.includes('Observation log 05')"),'hold native search result');
  await evaluate(`${ui(search)}.select()`);
  await call('Input.insertText',{text:'Observation log 48'});
  await until(()=>evaluate("window.queueProof.aborted.includes('Observation log 05')"),'changing the query cancels stale search');
  const visible=async n=>evaluate(`Boolean(${ui(stage(n)+' canvas.pdf-page')}?.width&&
     ${ui(stage(n)+' .pdf-text')}?.textContent.includes('Observation log ${n}'))`);
  for(const n of [7,15,25]){
    await valueOf(pager,String(n));
    await until(()=>evaluate('window.queueProof.held.includes('+n+')'),'hold page '+n);
  }
  for(const n of [32,18,38,26,42,30,46,41,48])await valueOf(pager,String(n));
  await until(()=>visible(48),'paint page 48 ahead of pending reads');
  await evaluate('window.releasePdfWork()');
  await until(()=>evaluate('window.queueProof.delivered.length===4'),'release four stale responses');
  const proof=await evaluate('window.queueProof');
  for(const n of [7,15,25])assert.ok(proof.aborted.includes(n),JSON.stringify(proof));
  await find('Observation log 48');
  await until(()=>evaluate(`Boolean(${ui(stage(48)+' .pdf-active-search')})`),'new search remains usable');
  assert.ok(await visible(48));
  await valueOf(pager,'7');
  await until(()=>evaluate(`Boolean(${ui(stage(7)+' canvas.pdf-page')}?.width&&${ui(stage(7)+' .pdf-text')}?.textContent.includes('Observation log 07'))`),
    'a canceled page can be freshly reloaded');
  assert.equal(await evaluate('document.querySelectorAll(".pdf-page-error").length'),0);
  assert.equal((await state()).revision,before.revision);
  assert.deepEqual(readFileSync(join(project,file)),source);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'queue.json'),JSON.stringify(proof,null,2));
  await shot('rapid-return-to-seven');
}
