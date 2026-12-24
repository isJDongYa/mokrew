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
import {existsSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

export async function peer(ctx,worker){
  const {instance,marker}=ctx.openPeer();
  let socket;
  try{
    const port=await ctx.until(()=>existsSync(marker)&&readFileSync(marker,'utf8').split(/\r?\n/)[0],'peer browser');
    const address='http://127.0.0.1:'+port+'/json/list';
    const target=await ctx.until(async()=>(await (await fetch(address)).json())
      .find(v=>v.type==='page'&&v.url===ctx.host.address.url+'/'),'second local view');
    socket=new WebSocket(target.webSocketDebuggerUrl);
    await once(socket,'open');
    let sequence=0;
    const call=(method,params)=>new Promise((resolve,reject)=>{
      const id=++sequence;
      const done=(fn,value)=>{
        clearTimeout(timeout);socket.removeEventListener('message',answer);fn(value);
      };
      function answer(event){
        const message=JSON.parse(event.data);
        if(message.id!==id)return;
        if(message.error)done(reject,new Error(message.error.message));
        else done(resolve,message.result);
      }
      const timeout=setTimeout(()=>done(reject,new Error('Peer timeout '+method)),8000);
      socket.addEventListener('message',answer);
      socket.send(JSON.stringify({id,method,params}));
    });
    const evaluate=async expression=>{
      const result=await call('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true});
      if(result.exceptionDetails)throw new Error(result.exceptionDetails.exception?.description);
      return result.result.value;
    };
    await call('Emulation.setDeviceMetricsOverride',{width:1530,height:960,deviceScaleFactor:1,mobile:false});
    const shoot=async label=>{
      const result=await call('Page.captureScreenshot',{format:'png'});
      writeFileSync(join(ctx.savedChecklistSamples,'peer-'+label+'.png'),Buffer.from(result.data,'base64'));
    };
    await worker({evaluate,shoot,call,pid:instance.pid});
  }finally{
    socket?.close();
    if(instance.exitCode===null){
      const exited=once(instance,'exit');
      instance.kill();await exited;
    }
  }
}

export async function selectSharedFiles({ui,until,firstChat},view){
    const click=async s=>{
      await until(()=>view.evaluate('Boolean('+ui(s)+')'),'available '+s);
      await view.evaluate(ui(s)+'.click()');
    };
    const chat='[data-session="'+firstChat.id+'"] .tree-label';
    if(!await view.evaluate('Boolean('+ui(chat)+')'))await click('#activity [data-rail-view="sessions"]');
    await click(chat);
    if(!await view.evaluate('Boolean('+ui('.file-list')+')'))await click('#activity [data-rail-view="files"]');
  }
