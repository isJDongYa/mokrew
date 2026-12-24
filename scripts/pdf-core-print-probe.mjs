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
import {readdirSync,statSync} from 'node:fs';
import {join} from 'node:path';

// Hold an actual page response after the runtime has rendered it. Cancelling must
// still discard the late result and every earlier sheet from that file.
export async function holdSecondPage(evaluate) {
  await evaluate(`(()=>{
    const original=window.fetch;
    const proof=window.printProbe={aborted:false,held:false,released:false};
    const pending=new Promise(resolve=>window.releasePrint=resolve);
    window.fetch=async(url,options)=>{
      if(url!=='/api/action'||typeof options?.body!=='string')return original(url,options);
      const {action,args}=JSON.parse(options.body);
      if(action!=='document.preview'||!args.print||args.page!==2)return original(url,options);
      window.fetch=original;
      options.signal.addEventListener('abort',()=>proof.aborted=true,{once:true});
      const response=await original(url,{...options,signal:undefined});
      const content=await response.clone().text();
      if(!response.ok||content.length<200)throw new Error('Missing real printable content');
      proof.held=true;
      await pending;
      proof.released=true;
      return response;
    };
  })()`);
}

export async function releaseSecondPage(evaluate,until) {
  await until(()=>evaluate('window.printProbe.aborted'),'the real print request is aborted');
  await evaluate('window.releasePrint()');
  await until(()=>evaluate('window.printProbe.released'),'release the delayed page');
  const proof=await evaluate('window.printProbe');
  assert.deepEqual(proof,{aborted:true,held:true,released:true});
  return proof;
}

export async function profileStage(call,downloads,operation) {
  const read=async()=>Object.fromEntries((await call('Performance.getMetrics')).metrics.map(({name,value})=>[name,value]));
  const before=await read();
  let directoryPeak=0,temporaryPeak=0,probes=0;
  function sample() {
    probes++;
    let all=0,tmp=0;
    for(const name of readdirSync(downloads)) {
      const size=statSync(join(downloads,name),{throwIfNoEntry:false})?.size??0;
      if(!name.endsWith('.pdf'))tmp+=size;
      all+=size;
    }
    directoryPeak=Math.max(directoryPeak,all);
    temporaryPeak=Math.max(temporaryPeak,tmp);
  }
  const monitor=setInterval(sample,5);
  const cpu=process.cpuUsage();
  const start=performance.now();
  try { await operation(); sample() } finally {clearInterval(monitor)}
  const wallMs=performance.now()-start;
  const used=process.cpuUsage(cpu);
  const after=await read();
  const rendererTaskMs=(after.TaskDuration-before.TaskDuration)*1000;
  assert.ok(Number.isFinite(rendererTaskMs));
  return {wallMs,rendererTaskMs,outsideRendererTasksMs:Math.max(0,wallMs-rendererTaskMs),
    scriptMs:(after.ScriptDuration-before.ScriptDuration)*1000,layoutMs:(after.LayoutDuration-before.LayoutDuration)*1000,
    rendererHeapBefore:before.JSHeapUsedSize,rendererHeapAfter:after.JSHeapUsedSize,
    hostCpuMs:(used.user+used.system)/1000,hostMaxRssKiB:process.resourceUsage().maxRSS,
    directoryPeak,temporaryPeak,probes,intervalMs:5};
}
