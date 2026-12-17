// Observe queueing at the real Documents.save boundary. Both calls must
// reach the same service and reject an externally modified fixture.
// Never hold a promise, change a response or overwrite the newer bytes.
import assert from 'node:assert/strict';
import { AsyncLocalStorage } from 'node:async_hooks';
import { readFileSync } from 'node:fs';

export async function saveRace({engine,id,workspace,revision,path,scope}) {
  const owner=engine.tree.startById('mokrew.documents');
  const context=new AsyncLocalStorage();
  const original=owner.save;
  const slot=Object.getOwnPropertyDescriptor(owner,'save');
  const initial=readFileSync(path);
  const stamp=performance.now();
  const elapsed=()=>performance.now()-stamp;
  const order=[];
  const events=[];
  owner.save=async function(document,...args) {
    const log=context.getStore();
    if(!log||document!==id)return original.call(this,document,...args);
    assert.equal(log.enter,undefined);
    log.enter=elapsed();
    order.push(log.name+' enter');
    try{return await original.call(this,document,...args)}
    catch(e){log.code=e.code;throw e}
    finally{log.leave=elapsed();order.push(log.name+' leave')}
  };
  const submit=(name)=> {
    const log={name,start:elapsed()};
    events.push(log);
    return context.run(log,async()=>{
      try {
        const reply=name==='manual'
          ?await engine.dispatch('document.save',{...scope,id,revision,workspace})
          :await engine.dispatch('tool.invoke',{...scope,workspace,name:'document_save',input:{id,revision}});
        log.finish=elapsed();
        assert.equal(reply.ok,false);
        assert.match(reply.text,/磁盘|外部/u);
      } catch(e) {
        log.finish=elapsed();
        assert.equal((e.cause??e).code,'pptx-save-conflict');
      }
      assert.equal(log.code,'pptx-save-conflict');
      assert(log.enter>=log.start&&log.leave>=log.enter&&log.finish>=log.leave);
      log.dispatchToService=log.enter-log.start;
      log.service=log.leave-log.enter;
      log.total=log.finish-log.start;
    });
  };
  try{
    for(const pair of [['manual','agent'],['agent','manual']]){
      const results=await Promise.allSettled(pair.map(submit));
      for(const result of results)if(result.status==='rejected')throw result.reason;
      const [first,second]=events.slice(-2);
      assert(second.start<first.finish,'did not submit both requests before first completion');
      assert.deepEqual(readFileSync(path),initial);
    }
  }finally{
    if(slot)Object.defineProperty(owner,'save',slot);else delete owner.save;
    context.disable();
  }
  return {events,order};
}
