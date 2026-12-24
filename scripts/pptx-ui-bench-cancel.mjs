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
// Queue a real tab selection on an independent CDP connection while the
// test host's own event loop is running the synchronous PresentationML parser.
import assert from 'node:assert/strict';
import {parentPort,workerData} from 'node:worker_threads';
import {once} from 'node:events';
import {setTimeout as wait} from 'node:timers/promises';
const {url,position,tab,file,phase}=workerData;
assert.equal(new URL(url).hostname,'127.0.0.1');
const ws=new WebSocket(url);
await once(ws,'open',{signal:AbortSignal.timeout(4000)});
const now=()=>performance.timeOrigin+performance.now();
let id=0;
async function call(method,params){
  const reply=once(ws,'message',{signal:AbortSignal.timeout(6000)});
  ws.send(JSON.stringify({id:++id,method,params}));
  const [message]=await reply,result=JSON.parse(message.data);
  assert.equal(result.id,id);assert(!result.error,JSON.stringify(result.error));
  return result.result;
}
const evaluate=async expression=>{
  const {result,exceptionDetails}=await call('Runtime.evaluate',{expression,returnByValue:true});
  assert(!exceptionDetails,JSON.stringify(exceptionDetails));return result.value;
};
async function click(point) {
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',
    {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
}
const quote=JSON.stringify,req='window.__pptxUiPerf.requests.slice('+position+').find(e=>e.action==="document.open")';
const data={phase,started:now()};
try{
  const point=async selector=>evaluate(`(()=>{
    const el=document.querySelector(${quote(selector)});if(!el)return;
    el.scrollIntoView({block:"nearest",inline:"nearest",behavior:"instant"});
    const r=el.getBoundingClientRect(),x=r.left+r.width/2,y=r.top+r.height/2;
    return r.width&&r.height&&el.contains(document.elementFromPoint(x,y))?{x,y}:undefined;
  })()`);
  const start=await point(file);assert(start,'destination file must be clickable');
  await click(start);
  let ready;
  do{
    data.open=await evaluate(req);
    if(data.open){
      if(phase==='mounted')ready=await evaluate('!!document.querySelector('+quote(tab.open)+')');
      else ready=now()-data.open.at>=(phase==='early'?10:260);
    }
    if(!ready)await wait(6);
  }while(!ready&&now()-data.started<30000);
  assert(ready,'open target was never reached');
  const back=await point(tab.target);assert(back,'return tab is not clickable');
  data.pressed=now();await click(back);data.replied=now();
  do{
    if(await evaluate('!!document.querySelector('+quote('.tab[data-active=true] '+tab.target)+')')){
      data.selected=now();break;
    }
    await wait(6);
  }while(now()-data.pressed<1200);
  parentPort.postMessage(data);
}finally{ws.close()}
