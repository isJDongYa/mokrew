// E-09: isolated real host cycles with no surviving document or AST reference.
// The normal workspace scope, disk fingerprints and close leases stay active.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {createHash,randomUUID} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {loadavg} from 'node:os';
import {PerformanceObserver} from 'node:perf_hooks';
import {basename,join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {setTimeout as wait} from 'node:timers/promises';

const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const json=(file,value)=>writeFileSync(file,JSON.stringify(value,null,2)+'\n',{flag:'wx'});
const read=file=>JSON.parse(readFileSync(file,'utf8'));
const fingerprint=tree=>readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const decks=['B300','P046','P115'];
const pages={P046:12,P115:160,B300:300};
// Diagnostics only. Keep the calling convention and return the original
// promise. A store write can be nested within a document method.
function observe(engine,provider){
  const events=[],restore=[];
  const gc=new PerformanceObserver(batch=>{
    for(const e of batch.getEntries())events.push({name:'gc',kind:e.detail.kind,start:e.startTime,end:e.startTime+e.duration});
  });
  gc.observe({entryTypes:['gc']});
  function watch(owner,key,name){
    const fn=owner[key],original=Object.getOwnPropertyDescriptor(owner,key);
    assert.equal(typeof fn,'function');
    owner[key]=function(...args){
      const event={name,start:performance.now()};
      events.push(event);
      const finish=()=>{event.end=performance.now()};
      try{
        const result=fn.apply(this,args);
        if(result instanceof Promise)result.then(finish,finish);
        else finish();
        return result;
      }catch(e){finish();throw e}
    };
    restore.push(()=>{if(original)Object.defineProperty(owner,key,original);else delete owner[key]});
  }
  watch(engine.store,'write','store.write');
  watch(provider,'open','provider.open');
  return async ()=>{
    await new Promise(resolve=>setImmediate(()=>setImmediate(resolve)));
    gc.disconnect();
    for(const reset of restore.reverse())reset();
    return events;
  };
}
async function measure(tree,large,file){
  const {RunningTree}=await import(pathToFileURL(resolve(tree,'node_modules/@mokrew/tree/dist/startup.js')));
  const area=mkdtempSync(file+'.workspace-');
  const home=join(area,'home'),project=join(area,'test');mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
  const root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
  const input={B300:large,P046:join(root,'pptx-01-operations-briefing.pptx'),P115:join(root,'pptx-70-large-composite-geometry.pptx')};
  const engine=new RunningTree(join(area,'state'));
  const report={version:fingerprint(tree),node:process.version,load:loadavg(),input:{},events:[]};
  const memory=()=>({...process.memoryUsage(),peakKiB:process.resourceUsage().maxRSS,active:process.getActiveResourcesInfo().length});
  try{
    const {id:workspace}=await engine.dispatch('workspace.add',{path:project});
    const provider=engine.tree.startById('mokrew.document.pptx');
    const documents=engine.tree.startById('mokrew.documents');
    const diagnostic=process.env.MOKREW_PPTX_REOPEN_PROFILE==='1'?observe(engine,provider):undefined;
    const doc=(name,args)=>engine.dispatch('document.'+name,{...args,workspace});
    const seen=new WeakSet(),prior=new Map();
    const path=key=>join(project,key+'.pptx');
    for(const key of decks){
      const source=readFileSync(input[key]);
      report.input[key]={file:basename(input[key]),sha:sha(source),bytes:source.length};
      writeFileSync(path(key),source,{flag:'wx'});
    }
    async function openAndClose(key,stage,content=key){
      const client=randomUUID();
      const before=memory(),cpu=process.cpuUsage();
      const begin=performance.now();
      const {id,revision,version,dirty}=await doc('open',{path:path(key),editor:true,pptxEditorClient:client});
      const loaded=performance.now();
      const openCpuMicros=process.cpuUsage(cpu);
      const instance=provider.get(id).native;
      const ast=instance.ast();
      assert.ok(!seen.has(instance)&&!seen.has(ast));
      seen.add(instance);seen.add(ast);
      assert.equal(!!dirty,false);
      assert.equal(ast.presentation.slides.length,pages[content]);
      const identity=sha(JSON.stringify(ast.presentation.slides.map(s=>[s.id,s.relationshipId,s.partPath])));
      const metadata={id,revision,version,identity};
      const previous=prior.get(key);
      if(stage==='initial')prior.set(key,metadata);
      else if(stage==='reopen')assert.deepEqual(metadata,previous);
      else{
        assert.equal(id,previous.id);assert.notEqual(version,previous.version);assert.ok(revision>previous.revision);
        assert.equal(identity,prior.get(content).identity);
      }
      const opened=memory(),previewStart=performance.now();
      const count=(await doc('preview',{id,view:'workbench'})).content.presentation.slides.length;
      const previewMs=performance.now()-previewStart;
      assert.equal(count,pages[content]);
      const closeStart=performance.now();
      const {released}=await doc('releasePptxEditor',{id,client,revision});
      const releaseMs=performance.now()-closeStart;
      assert.equal(released,true);
      assert.throws(()=>provider.get(id),/文档未打开/u);
      assert(Object.values(instance.retainedState()).every(n=>n===0));
      const closed=memory();
      assert.equal(documents.engines.size,0);
      assert.equal(documents.originals.size,0);
      assert.equal(documents.sourceStamps.size,0);
      const stored=engine.store.read().documents.find(e=>e.id===id);
      assert.equal(stored.path,path(key));assert.equal(stored.history.length,0);assert.equal(stored.version,version);
      assert.equal(sha(readFileSync(path(key))),report.input[content].sha);
      report.events.push({key,stage,content,...metadata,slides:count,begin,loaded,openMs:loaded-begin,openCpuMicros,previewMs,releaseMs,
        before,opened,closed,retained:instance.retainedState(),released});
    }
    for(const stage of ['initial','reopen'])for(const key of decks)await openAndClose(key,stage);
    report.peakKiB=process.resourceUsage().maxRSS;
    // Outside timed pairs, replace only a generated test copy after release.
    writeFileSync(path('P046'),readFileSync(input.P115));
    await openAndClose('P046','changed','P115');
    if(diagnostic)report.profile=await diagnostic();
    json(file,report);
  }finally{
    await engine.close();
    rmSync(area,{recursive:true,force:true});
  }
}
const [first,second,large,folder,sequence='ABBAABBA']=process.argv.slice(2);
if(first==='--run'){
  await measure(second,large,folder);
}else{
  assert.ok(folder&&process.env.MOKREW_TEST1_DIR&&/^(?:AB|BA)+$/u.test(sequence));
  const trees={A:first,B:second};
  const trials=[],out=resolve(folder);
  mkdirSync(out);
  for(const [index,tag] of [...sequence].entries()){
    while(loadavg()[0]>Number(process.env.MOKREW_PPTX_MAX_LOAD??Infinity))await wait(4000);
    const file=join(out,index+'-'+tag+'.json');
    const child=spawnSync(process.execPath,[fileURLToPath(import.meta.url),'--run',trees[tag],large,file],
      {stdio:'inherit',timeout:240_000});
    assert.equal(child.status,0,child.error?.message);
    const data=read(file);
    assert.equal(data.version,fingerprint(trees[tag]));
    if(index)assert.deepEqual(data.input,trials[0].input);
    trials.push({index,tag,...data});
    console.log(index,tag,...data.events.filter(t=>t.stage==='reopen').map(t=>[t.key,t.openMs.toFixed(2)]));
  }
  const round=n=>Math.round(n*100)/100;
  const stats=values=>{
    const s=values.slice().sort((x,y)=>x-y),i=Math.floor(s.length/2);
    return {n:s.length,p50:round((s[i]+s[Math.ceil(s.length/2)-1])/2),max:round(s.at(-1)),spread:round(s.at(-1)-s[0])};
  };
  const groups=[];
  for(const stage of ['initial','reopen'])for(const key of decks){
    const subset=trials.map(t=>({...t.events.find(e=>e.key===key&&e.stage===stage),tag:t.tag}));
    assert.equal(new Set(subset.map(t=>t.identity)).size,1);
    for(const name of ['openMs','previewMs','releaseMs']){
      const values=tag=>subset.filter(t=>t.tag===tag).map(t=>t[name]);
      const earlier=values('A'),later=values('B');
      const a=stats(earlier),b=stats(later);
      groups.push({stage,key,name,a,b,faster:later.filter((n,i)=>n<earlier[i]).length,percent:round((b.p50/a.p50-1)*100)});
    }
  }
  json(join(out,'summary.json'),{sequence,groups,trials});
}
