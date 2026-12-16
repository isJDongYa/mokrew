// An independent run mode for short queries. Start one isolated worker per
// build, then grant a turn to one worker at a time. No IPC is timed as part
// of a document_* call. Read scenarios include waiting in their wall time.
// An edit task is one turn unless A-04 explicitly requests one turn per
// preflight, write and read-back triplet. The latter retains waiting in
// task wall time as well as recording each wait separately.
import assert from 'node:assert/strict';
import { fork } from 'node:child_process';
import { on,once } from 'node:events';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';

export async function pairedReads(variants,out,round,timeout) {
  const workers=variants.map(({path,version})=>{
    const start=performance.now();
    const child=fork(new URL('./pptx-agent-bench-runtime.mjs',import.meta.url),[path,out,version,String(round)],{
      timeout,env:{...process.env,MOKREW_DOCUMENT_TREE:path,MOKREW_AGENT_PERF_OUTPUT:out}});
    const exit=once(child,'exit').then(([code,signal])=>({round,version,ms:performance.now()-start,code,signal}));
    const messages=on(child,'message',{close:['exit']});
    return {child,exit,messages,version};
  });
  const next=async worker=>{
    const message=await worker.messages.next();
    assert(!message.done,worker.version+' stopped before its peer');
    return message.value[0];
  };
  const turns=[];
  try {
    const labels=await Promise.all(workers.map(next));
    while(true){
      assert.deepEqual(labels[0],labels[1]);
      if(labels[0]==='finished')break;
      for(const [index,worker]of workers.entries()){
        turns.push({label:labels[index],version:worker.version});
        worker.child.send('go');
        labels[index]=await next(worker);
      }
    }
    for(const {child}of workers)child.send('go');
    return await Promise.all(workers.map(w=>w.exit));
  }finally{
    for(const {child,messages}of workers){
      await messages.return();
      if(child.exitCode===null&&child.signalCode===null)child.kill();
    }
    writeFileSync(join(out,'turns-'+round+'.json'),JSON.stringify(turns)+'\n');
  }
}
