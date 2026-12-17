// Child process of check-pptx-agent-performance.mjs. Keep process state,
// authorization, open documents and the memory sampler separate per build.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { appendFileSync,mkdtempSync,readFileSync,writeFileSync,rmSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { Worker } from 'node:worker_threads';
import { once } from 'node:events';
import { unzipSync } from 'fflate';
import { queries } from './pptx-agent-bench-reads.mjs';
import { edits } from './pptx-agent-bench-edits.mjs';

const [tree,out,version,round]=process.argv.slice(2);
const run=JSON.parse(readFileSync(join(out,'run.json')));
const lock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
assert.equal(lock,run.versions.find(v=>v.version===version).lock);
const choose=new RegExp(run.filter);
if(run.coordinated){
  const selected=run.pairedEdits?edits:queries;
  assert(selected.some(([id])=>choose.test(id)));
  assert(!(run.pairedEdits?queries:edits).some(([id])=>choose.test(id)));
}
const saveRace=run.saveRace?(await import('./pptx-agent-save-overlap.mjs')).saveRace:undefined;
async function ready(label){
  const reply=once(process,'message');
  process.send(label);
  const [command]=await reply;
  assert.equal(command,'go');
}
const hash=data=>createHash('sha256').update(data).digest('hex');
const now=()=>performance.now();
const root=mkdtempSync(join(out,'run-'));
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
const diagnostic=run.diagnostic?await import('./pptx-agent-bench-diagnostics.mjs'):undefined;
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const engine=new RunningTree(join(root,'state'));
const {id:workspace}=await engine.dispatch('workspace.add',{path:root});
const usage=new BigInt64Array(new SharedArrayBuffer(8));
const sampler=new Worker(`const {parentPort,workerData}=require('node:worker_threads');
setInterval(()=>{const rss=BigInt(process.memoryUsage.rss());if(rss>Atomics.load(workerData,0))Atomics.store(workerData,0,rss)},10);
parentPort.postMessage('ready');`,{eval:true,workerData:usage});
await once(sampler,'message');
const emit=value=>appendFileSync(join(out,'trace.jsonl'),JSON.stringify(value)+'\n');
const readInput=key=>readFileSync(join(out,'inputs',key+'.pptx'));
const command=(action,fields)=>({kind:'presentation.'+action,...fields});
const batch=(...commands)=>({kind:'document.batch',commands});
const size=json=>Buffer.byteLength(JSON.stringify(json)??'');
const count=(row,depth=0)=>{
  if(!row||depth>3||typeof row!=='object')return 0;
  if(Array.isArray(row.items))return row.items.length;
  return Object.values(row).reduce((total,item)=>total+count(item,depth+1),0);
};
const comparable=state=>[state.revision,state.dirty,state.canUndo,state.canRedo,state.cursor,state.cleanCursor,state.astRevision];
let failures=0;
async function test(group,key,lane,fn) {
  const tag={group,key,lane,round:Number(round),version};
  const trace={...tag,source:run.manifest[key].hash,steps:[],checks:{},pid:process.pid,lock};
  const original=readInput(key);
  assert.equal(hash(original),trace.source);
  const path=join(root,group+'-'+key+'-'+lane+'.pptx');
  const baseline=join(root,group+'-'+key+'-'+lane+'-source.pptx');
  writeFileSync(path,original);writeFileSync(baseline,original);
  let id,native,step='prepare',revision,sequence=0;
  // The resource call and tool reads must belong to the same authorized
  // session, including on cold reopen. Never adopt an unowned open document.
  const scope=group==='Q-18'||run.streamImages||run.modelResource?{session:(await engine.dispatch('session.new',{workspace,name:'Read PPTX resources'})).id}:{};
  const record=(action,started,details={})=>{
    const entry={action,step,ms:now()-started,...details};
    if(diagnostic){
      entry.started=started;entry.probes=diagnostic.take();entry.cache=native?.pageCacheStats();
      if(action==='document_save')entry.compilation=native?.lastCompilation();
    }
    trace.steps.push(entry);return entry;
  };
  async function measure(action,fn,details={}){
    diagnostic?.take();
    const started=now();
    try {const data=await fn();record(action,started,details);return data}
    catch(e){record(action,started,{...details,rejected:true});throw e}
  }
  const status=()=>engine.dispatch('document.status',{id,...scope});
  async function direct(op,fields={}){
    return measure('document.'+op,()=>engine.dispatch('document.'+op,{id,...scope,...fields}));
  }
  const open=async()=>{
    ({id}=await direct('open',{workspace,path}));
    native=engine.tree.startById('mokrew.document.pptx').get(id).native;
    revision=(await status()).revision;
    assert(native.state().nativeAst);
  };
  const close=async()=>{if(id){await direct('discard');id=undefined;native=undefined}};
  async function tool(name,args={},label){
    diagnostic?.take();
    const started=now(),request={id,...args};
    let route,body,transfer=0,resource=0,assets=0,result,firstByte,detailRegistration;
    try{
      let reply=await engine.dispatch('tool.invoke',{workspace,...scope,name,input:request});
      route=now();
      if(reply.detailResource){
        detailRegistration=reply.detailResource;
        const bytes=engine.resources.bytes(reply.detailResource);
        resource=bytes.length;
        reply=JSON.parse(bytes.toString());
      }
      if(!reply.ok)throw Error(reply.text);
      if(name==='document_render'){
        let data;
        if(run.streamImages) {
          const resourceId=reply.resources[0];
          engine.resources.get(resourceId,{sessionId:scope.session,workspaceId:workspace});
          const stream=engine.resources.stream(resourceId,new AbortController().signal);
          const chunks=[];
          for await(const bytes of stream.body){
            if(bytes.length)firstByte??=now()-started;
            chunks.push(bytes);
          }
          data=Buffer.concat(chunks);
          assert(data.length>0&&data.length===stream.size);
          assert.equal(stream.asset.file,hash(data));
        }else data=engine.resources.bytes(reply.resources[0]);
        assets=data.length;transfer=now()-route;
        const meta=args.resource?{}:JSON.parse(reply.text);
        body=now();
        result={meta,bytes:data};
      }else{
        transfer=now()-route;
        result=JSON.parse(reply.text);
        body=now();
      }
      const entry=record(name,started,{label,revision:result?.document?.revision??result?.revision??revision});
      if(diagnostic&&detailRegistration)entry.detailRegistration=hash(detailRegistration);
      if(firstByte!==undefined)entry.firstByte=firstByte;
      entry.invoke=route-started;entry.consume=body-route-transfer;entry.transfer=transfer;
      entry.detailBytes=resource;entry.assetBytes=assets;entry.replyBytes=Buffer.byteLength(reply.text);
      entry.requestBytes=size(request);
      if(result?.content) {
        entry.astRevision=result.content.revision;
        entry.contentBytes=size(result.content);
        entry.items=count(result.content.pptx);
        entry.live=result.document.readSource==='live';
      }
      return result;
    }catch(e){
      record(name,started,{rejected:true,label,revision,requestBytes:size(request),reason:e.code??e.name});throw e;
    }
  }
  async function unchanged(runRead) {
    const current=native.ast(),before=native.state(),identity=comparable(await status());
    try{return await runRead()}
    finally {
      assert.strictEqual(native.ast(),current,'read replaced AST root');
      assert.deepEqual(native.state(),before);
      assert.deepEqual(comparable(await status()),identity);
    }
  }
  async function read(selector,page,label){
    return unchanged(async()=>{
      const result=await tool('document_read',{pptx:selector,page},label??selector?.scope??'default');
      assert.equal(result.document.readSource,'live');assert.equal(result.document.revision,revision);
      assert.equal(result.content.revision,native.state().revision);
      return result.content;
    });
  }
  async function render(fields,label){
    return unchanged(async()=>{
      const {meta,bytes}=await tool('document_render',fields,label);
      assert(bytes.length);
      const digest=hash(bytes);
      if(!fields.resource) {
        assert.equal(digest,meta.sha256);
        assert.equal(meta.revision,native.state().revision);
      }
      return {digest,length:bytes.length,meta};
    });
  }
  async function edit(op,entry=lane,override={}){
    if(entry==='command'&&(await status()).mode!=='edit'){
      await direct('mode',{edit:true,revision});revision=(await status()).revision;
    }
    const before=await status(),previous=native.ast();
    const args={command:op,revision,...override};
    const result=entry==='command'?await direct('command',args)
      :await tool('document_edit',{enterEdit:true,requestId:group+'-'+(++sequence),...args},op.kind);
    const after=await status();
    assert.equal(after.revision,before.revision+1,'one editing revision');
    assert.notStrictEqual(native.ast(),previous);assert(after.dirty);assert(after.canUndo);
    assert.equal(native.state().legacyFallbackCount,0);
    revision=after.revision;
    const pages=new Set(previous.presentation.slides);
    const reused=native.ast().presentation.slides.filter(slide=>pages.has(slide)).length;
    trace.steps.at(-1).retainedSlides=reused;trace.steps.at(-1).totalSlides=pages.size;
    return result;
  }
  async function undo(direction='undo'){
    const before=revision;
    await direct('command',{revision,direction});revision=(await status()).revision;
    assert.equal(revision,before+1);
  }
  async function save(route='tool',fields={}){
    const before=revision,disk=readFileSync(path),prior=hash(disk);
    const result=route==='tool'?await tool('document_save',{revision,...fields}):await direct('save',{revision,...fields});
    const after=await status();
    assert(!after.dirty&&!native.state().dirty);assert(after.revision>before);
    revision=after.revision;
    const saved=readFileSync(path),digest=hash(saved);
    assert.equal(after.version,digest);
    const left=unzipSync(disk),right=unzipSync(saved);
    const changed=[...new Set([...Object.keys(left),...Object.keys(right)])].filter(name=>
      !name.endsWith('/')&&(!left[name]||!right[name]||!Buffer.from(left[name]).equals(right[name])));
    trace.steps.at(-1).disk={prior,digest,bytes:saved.length,changed,revision};
    return {result,changed,bytes:saved};
  }
  const reopen=async()=>{const current=id;await close();await open();assert.notEqual(id,current);assert(!native.state().dirty)};
  const references=[];
  async function reference(){
    const entry=await direct('open',{workspace,path:baseline});
    references.push(entry.id);return entry.id;
  }
  async function scopedResource(resource,label) {
    assert(scope.session);
    const request={id,resource,revision,workspace,...scope};
    const asset=await unchanged(()=>measure('document.resource',()=>engine.dispatch('document.resource',request),{label,revision}));
    assert.equal(asset.mime,label);
    const data=Buffer.from(asset.base64,'base64');
    const event=trace.steps.at(-1);
    event.assetBytes=data.length;event.replyBytes=size(asset);
    const digest=await measure('resource-digest',()=>hash(data),{label,assetBytes:data.length});
    await assert.rejects(()=>unchanged(()=>measure('resource-stale',()=>engine.dispatch('document.resource',
      {...request,revision:revision+1}),{label,revision})),/版本/);
    return [data.length,digest];
  }
  const turn=run.coordinated?async phase=>{
    const start=now();
    await ready([group,key,lane,phase]);
    (trace.waiting??=[]).push({phase,ms:now()-start});
  }:undefined;
  const body={turn,pairedCommands:run.pairedCommands,scopedResource,modelResource:run.modelResource,modelBurst:run.modelBurst??1,editSequence:run.editSequence??4,repeatRequests:run.repeatRequests,
    slideWindow:run.slideWindow??16,slideIndex:run.slideIndex&&version==='candidate',
    saveRace:saveRace?()=>saveRace({engine,id,workspace,revision,path,scope}):undefined,warmReads:run.warmReads,reference,get native(){return native},get revision(){return revision},get id(){return id},get ast(){return native.ast().presentation},
    group,key,lane,trace,checks:trace.checks,readInput,hash,measure,record,now,original,path,baseline,command,batch,open,close,status,direct,
    tool,read,render,edit,undo,save,reopen,unchanged,set step(value){step=value},
    diskUnchanged:()=>assert.equal(hash(readFileSync(path)),trace.source,'disk was modified before save')};
  if(run.pairedEdits)await turn('edit-task');
  diagnostic?.take();
  const started=now();
  trace.rssStart=process.memoryUsage.rss();Atomics.store(usage,0,BigInt(trace.rssStart));
  try{
    await fn(body);
    trace.ok=true;
  }catch(e){
    trace.ok=false;trace.error={step,message:e.message.slice(0,500),source:e.stack?.split('\n').filter(line=>line.includes('pptx-agent-bench-')).slice(0,3)};
    failures++;console.error(group,key,lane,e.message.slice(0,250),trace.error.source);
  }finally{
    await close();
    for(const other of references)await direct('discard',{id:other});
    trace.ms=now()-started;trace.rssPeak=Math.max(Number(Atomics.load(usage,0)),process.memoryUsage.rss());
    trace.processPeak=process.resourceUsage().maxRSS*1024;
    if(diagnostic)trace.gc=await diagnostic.collections(started,trace.ms);
    emit(trace);console.log(version,round,group,key,lane,trace.ok,Math.round(trace.ms)+'ms');
    if(run.retainEdited && trace.ok){
      const outputs=trace.steps.filter(s=>s.disk);
      assert.equal(outputs.length,1);
      const data=readFileSync(path);
      assert.equal(hash(data),outputs[0].disk.digest);
      writeFileSync(join(out,version+'-'+key+'.pptx'),data,{flag:'wx'});
    }
    rmSync(path,{force:true});rmSync(baseline,{force:true});
  }
}
try {
  for(const [id,key,body] of queries)if(choose.test(id))for(const lane of run.routes)await test(id,key,lane,body);
  for(const [id,key,body] of edits)if(choose.test(id))await test(id,key,'tool',body);
  if(run.coordinated){
    await ready('finished');
    process.disconnect();
  }
}finally {
  await sampler.terminate();await engine.close();diagnostic?.stop();rmSync(root,{recursive:true,force:true});
}
if(failures)process.exitCode=1;
