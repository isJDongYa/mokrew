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
import {once} from 'node:events';

export async function connectChild({debugHttp,call,until},except=[]){
  const {targetInfo}=await call('Target.getTargetInfo',{});
  const page=await until(async()=>(await fetch(debugHttp+'/json/list').then(r=>r.json())).find(
    row=>row.type==='page'&&row.id!==targetInfo.targetId&&!except.includes(row.id)&&row.url===targetInfo.url),'second workbench debugger target');
  const socket=new WebSocket(page.webSocketDebuggerUrl);
  await once(socket,'open',{signal:AbortSignal.timeout(8000)});
  let serial=0;
  const invoke=(method,params)=>new Promise((resolve,reject)=>{
    if(socket.readyState!==WebSocket.OPEN){reject(Error('Second window was closed'));return}
    const id=++serial;
    const remove=()=>{socket.removeEventListener('message',handle);clearTimeout(timer)};
    const handle=event=>{
      const reply=JSON.parse(event.data);
      if(reply.id!==id)return;
      remove();
      if(reply.error)reject(Error(reply.error.message));
      else resolve(reply.result);
    };
    const timer=setTimeout(()=>{remove();reject(Error('Second window timed out on '+method))},8000);
    socket.addEventListener('message',handle);
    socket.send(JSON.stringify({id,method,params}));
  });
  const evaluate=async expression=>{
    const report=await invoke('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true});
    if(report.exceptionDetails)throw Error(report.exceptionDetails.exception?.description??report.exceptionDetails.text);
    return report.result.value;
  };
  return {id:page.id,call:invoke,evaluate,close:()=>socket.close()};
}
