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
// A second CDP client drives the isolated window from its own event loop.
// The Host shares the check-desktop event loop and can block ordinary timers.
import {workerData,parentPort} from 'node:worker_threads';
import {once} from 'node:events';
import {setTimeout as wait} from 'node:timers/promises';
import {readFileSync,statSync} from 'node:fs';
import assert from 'node:assert/strict';

const {url,path}=workerData;
assert.equal(new URL(url).hostname,'127.0.0.1');
const clock=()=>performance.timeOrigin+performance.now();
const connection=new WebSocket(url);
await once(connection,'open',{signal:AbortSignal.timeout(4000)});
const marks=[];
const armed=process.env.MOKREW_UI_DENSE_CADENCE==='inflight';
const firstRequest=Promise.withResolvers();
connection.addEventListener('message',event=>{
  const {id,error,result}=JSON.parse(event.data);
  if(!id)return;
  if(id===100){
    if(error||result?.exceptionDetails)firstRequest.reject(new Error('Could not observe first save'));
    else firstRequest.resolve(result.result.value);
    return;
  }
  const entry=marks[id-1];
  entry.reply=clock();
  if(error)entry.error=error;
});
const send=(key,vk,modifiers=0,text)=>{
  for(const type of ['keyDown','keyUp']){
    const id=marks.length+1;
    const params={type,key,code:key==='F2'?key:'Key'+key.toUpperCase(),windowsVirtualKeyCode:vk,modifiers,
      text:type==='keyDown'?text:undefined};
    marks.push({id,at:clock(),key,type});
    connection.send(JSON.stringify({method:'Input.dispatchKeyEvent',id,params}));
  }
};
const writes=[],revisions=[];
let stamp=statSync(path,{bigint:true}).mtimeNs;
const ticker=setInterval(()=>{
  const value=statSync(path,{bigint:true}).mtimeNs;
  if(value!==stamp){
    const bytes=readFileSync(path);
    revisions.push(bytes);
    writes.push({at:clock(),bytes:bytes.length});stamp=value;
  }
},5);
try{
  // Keep the original cadence for existing measurements. Short documents
  // can finish in under 100 ms, so also exercise a quicker burst of input.
  const cadence=armed?[0,24,18]:process.env.MOKREW_UI_DENSE_CADENCE==='rapid'?[15,24,18]:[22,35,45];
  let firstObserved;
  send('s',83,4);
  if(armed){
    // Observe the request already sent by the real shortcut. Do not hold
    // its response or slow down the Host to manufacture an overlap.
    const expression=`new Promise(resolve=>{
      const start=performance.now();
      function check(){
        const req=window.__pptxUiPerf.requests.find(r=>r.action==='document.save');
        if(req||performance.now()-start>5000)resolve(req?.at);
        else setTimeout(check,4);
      }
      check();
    })`;
    connection.send(JSON.stringify({id:100,method:'Runtime.evaluate',params:{expression,returnByValue:true,awaitPromise:true,timeout:6000}}));
    firstObserved=await firstRequest.promise;
    assert.ok(firstObserved>=marks[0].at-2,'first save not observed after shortcut');
  }else await wait(cadence[0]);
  send('F2',113);
  await wait(cadence[1]);send('b',66,0,'b');
  await wait(cadence[2]);send('s',83,4);
  const end=clock()+12000;
  while(marks.some(m=>!m.reply)&&clock()<end)await wait(10);
  while(writes.length<2&&clock()<end)await wait(15);
  assert.ok(marks.every(m=>m.reply&&!m.error));
  parentPort.postMessage({marks,writes,revisions,cadence,firstObserved});
}finally{clearInterval(ticker);connection.close()}
