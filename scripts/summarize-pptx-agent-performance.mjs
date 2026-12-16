// node scripts/summarize-pptx-agent-performance.mjs A A15 Q DESKTOP OUTPUT
import assert from 'node:assert/strict';
import { readFileSync,writeFileSync,mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { gzipSync } from 'node:zlib';
import { createHash } from 'node:crypto';

// --subset FOLDER OUT EXPECTED_SCENARIOS [PROBE] for independent before/after checks.
// --desktop-only ENGINE_BATCH OUT DESKTOP_BATCH for authorization and conflict tests.
const args=process.argv.slice(2),subset=args[0]==='--subset',uiOnly=args[0]==='--desktop-only';
const [edits,consecutive,queries,desktop,output,diagnostic]=subset?
  [args[1],null,null,null,args[2],args[4]]:uiOnly?[args[1],null,null,args[3],args[2]]:args;
const read=(path,name)=>JSON.parse(readFileSync(join(path,name)));
const versions=['baseline','candidate'];
const source=[edits,consecutive,queries].filter(Boolean).map(folder=>({
  run:read(folder,'run.json'),workers:uiOnly?[]:read(folder,'children.json'),
  traces:uiOnly?[]:readFileSync(join(folder,'trace.jsonl'),'utf8').trim().split('\n').map(line=>JSON.parse(line))
}));
const desktopRows=desktop?read(desktop,'desktop.json'):[];
const {rounds,manifest,warmReads=0}=source[0].run;
for(const batch of source){
  for(const k of ['machine','ram','arch','os','node','rounds','versions','manifest'])assert.deepEqual(batch.run[k],source[0].run[k]);
  assert.equal(batch.run.warmReads??0,warmReads);
  assert.equal(batch.run.editSequence??4,source[0].run.editSequence??4);
  assert.equal(batch.run.modelBurst??1,source[0].run.modelBurst??1);
  if(batch.run.modelBurst===16){
    assert(batch.run.modelResource&&batch.run.filter==='^Q-12$');
    for(const row of batch.traces.filter(t=>t.ok)){
      const select=action=>row.steps.filter(s=>s.action===action);
      assert.equal(select('document_read').length,6+warmReads);
      for(const action of ['document.resource','resource-stale','resource-digest']){
        const calls=select(action);
        assert.equal(calls.length,(6+warmReads)*16);
        for(const call of calls) {
          assert.equal(!!call.rejected,action==='resource-stale');
          if(!call.rejected)assert.equal(call.assetBytes,888);
        }
      }
    }
  }
  if(batch.run.pairedCommands&&!uiOnly){
    assert(batch.run.pairedEdits&&batch.run.filter==='^A-04$');
    const expected=['edit-task',...Array.from({length:batch.run.editSequence},(_,n)=>'command-'+(n+1))];
    for(const row of batch.traces.filter(t=>t.ok)){
      assert.deepEqual(row.waiting.map(w=>w.phase),expected);
      assert(row.waiting.every(w=>Number.isFinite(w.ms)&&w.ms>=0));
    }
  }
  if(batch.run.editSequence===32){
    assert(batch.traces.every(row=>row.group==='A-04'));
    for(const row of batch.traces.filter(t=>t.ok)){
      assert.equal(row.checks.operations,32);
      for(let i=1;i<=32;i++){
        const steps=row.steps.filter(s=>s.step==='edit-'+i&&s.action!=='document.discard');
        assert.deepEqual(steps.map(s=>s.action),['document_edit','document_edit','document_read']);
        assert.equal(steps[0].label,'preflight');
        assert.equal(steps[0].revision+1,steps[1].revision);
        assert.equal(steps[2].revision,steps[1].revision);
      }
    }
  }
  if(!uiOnly)assert.equal(batch.workers.length,rounds*2);
  for(const row of desktopRows)if(row.ok){
    assert.equal(row.build,batch.run.versions.find(item=>item.version===row.version).lock);
    assert.equal(row.input,manifest.P046.hash);assert.equal(row.external,manifest.P047.hash);
  }
  if(!batch.run.slideIndex&&batch.run.slideWindow!==undefined){
    const complete=batch.traces.filter(row=>row.group==='A-03'&&row.ok);
    if(complete.length){
      const expected=complete[0].checks.summaryDigest;
      assert(expected&&complete.every(row=>!row.checks.indexOnly&&row.checks.summaryDigest===expected));
      assert(complete.every(row=>row.checks.limit===batch.run.slideWindow&&
        row.checks.reads===3+Math.ceil(300/batch.run.slideWindow)));
    }
  }
  if(batch.run.slideIndex){
    for(let round=1;round<=rounds;round++){
      const [old,current]=versions.map(version=>batch.traces.find(r=>r.round===round&&r.version===version));
      assert(old.ok&&current.ok&&old.group==='A-03'&&current.group==='A-03');
      assert(!old.checks.indexOnly&&current.checks.indexOnly);
      assert.equal(old.checks.reads,current.checks.reads);
      assert(old.checks.indexDigest&&old.checks.indexDigest===current.checks.indexDigest);
    }
  }
  for(const row of batch.traces){
    assert.equal(row.lock,batch.run.versions.find(item=>item.version===row.version).lock);
    assert.equal(row.source,manifest[row.key].hash);
  }
}
assert(source.every(batch=>!batch.run.diagnostic),'diagnostic samples must not be mixed with normal timings');
// Closing and releasing after a query previously inherited the last phase's
// name. Keep that physical cost in the raw timeline and wall time only.
const queryStep=s=>s.action!=='document.discard';
const readAction=s=>['document_read','document_render','document.resource'].includes(s.action);
const raw={units:{duration:'ms',size:'bytes',timeSource:'performance.now'},source,desktop:desktopRows};
if(source[0].run.coordinated&&!uiOnly){
  assert(subset,'A paired-read report expects one input folder');
  raw.turns=Array.from({length:rounds},(_,i)=>{
    const turns=read(edits,'turns-'+(i+1)+'.json');
    const order=i%2===0?versions:[...versions].reverse();
    assert(turns.length>0&&turns.length%2===0);
    for(const version of order){
      const phases=source[0].traces.filter(r=>r.version===version&&r.round===i+1)
        .flatMap(row=>row.waiting.map(({phase})=>[row.group,row.key,row.lane,phase]));
      assert.deepEqual(turns.filter(t=>t.version===version).map(t=>t.label),phases);
    }
    for(let n=0;n<turns.length;n+=2){
      assert.deepEqual(turns.slice(n,n+2).map(t=>t.version),order);
      assert.deepEqual(turns[n].label,turns[n+1].label);
    }
    return turns;
  });
}
const times=a=>a.filter(Number.isFinite).sort((a,b)=>a-b);
const median=a=>{
  const x=times(a);if(!x.length)return null;
  return (x[(x.length-1)>>1]+x[x.length>>1])/2;
};
const round=n=>n===null?null:Math.round(n*1e4)/1e4;
const stats=series=>{
  const x=times(series),m=median(x);
  return {n:x.length,p50:round(m),max:round(x.at(-1)??null),min:round(x[0]??null),
    mad:round(median(x.map(value=>Math.abs(value-m))))};
};
const sum=(steps,field)=>steps.reduce((n,s)=>n+(s[field]??0),0);
const by=(rows,get)=>{
  const map=new Map();
  for(const row of rows){const key=get(row);if(!map.has(key))map.set(key,[]);map.get(key).push(row)}
  return map;
};
function scenario(row){
  return [row.group,row.key,row.lane,row.checks?.variant,row.checks?.mode,row.checks?.final].filter(Boolean).join('/');
}
const all=source.flatMap((batch,k)=>batch.traces.map((row,index)=>({...row,trace:[k,index]})));
for(const [index,row] of desktopRows.entries())all.push({...row,group:'A-07+A-10',key:'P046',lane:'desktop',
  ms:row.actions?.reduce((n,s)=>['manual-to-agent','agent-to-painted','show-conflict','cancel','select-copy','confirm-to-save'].includes(s.action)?n+s.ms:n,0),
  steps:row.actions?.map(a=>({...a,step:a.action,rejected:a.ok===false||a.action==='reject-shared-tab'}))??[],
  trace:['desktop',index]});
const taskMs=row=>{
  if(row.group.startsWith('Q-'))return sum(row.steps.filter(s=>s.step==='live-first'&&queryStep(s)),'ms');
  if(row.group==='A-12')return row.checks.wall;
  if(row.group==='A-15')return row.checks.total;
  if(row.group==='A-05')return row.checks.elapsed;
  return row.ms;
};
function summarize(rows){
  const ok=rows.filter(r=>r.ok);
  const slow=ok.toSorted((a,b)=>taskMs(b)-taskMs(a))[0];
  const allSteps=ok.flatMap(r=>r.steps);
  const slowStep=allSteps.reduce((prev,s)=>!prev||s.ms>prev.ms?s:prev,null);
  const groups=by(allSteps,s=>s.step+'/'+s.action+(s.label?'/'+s.label:''));
  const stages=[];
  for(const [stage,steps] of groups){
    const item={stage,ms:stats(steps.map(s=>s.ms)),rejected:steps.filter(s=>s.rejected).length};
    for(const key of ['invoke','firstByte','transfer','consume','items','replyBytes','detailBytes','assetBytes','requestBytes','retainedSlides']){
      const values=steps.map(s=>s[key]).filter(Number.isFinite);
      if(values.length)item[key]=stats(values);
    }
    const replied=steps.filter(s=>s.replyBytes>0&&!s.rejected);
    const returned=steps.filter(s=>s.items>0&&!s.rejected);
    if(replied.length)item.msPerKiB=stats(replied.map(s=>s.ms*1024/s.replyBytes));
    if(returned.length)item.msPerProjectedItem=stats(returned.map(s=>s.ms/s.items));
    stages.push(item);
  }
  const filter=(row,f)=>sum(row.steps.filter(f),'ms');
  const cost=(action)=>stats(ok.map(row=>filter(row,s=>s.action===action)));
  const query=ok[0]?.group.startsWith('Q-');
  return {
    n:rows.length,passed:ok.length,failed:rows.length-ok.length,
    expectedRejections:allSteps.filter(s=>s.rejected).length,
    task:stats(ok.map(taskMs)),wall:stats(ok.map(row=>row.ms)),
    ...(query?{byPhase:Object.fromEntries(['original-first','original-repeat','live-first','live-repeat','reloaded-first','reloaded-repeat']
      .map(label=>[label,stats(ok.map(row=>filter(row,s=>s.step===label&&queryStep(s))))]))}:{}),
    ...(query&&warmReads?{
      perWarmPass:stats(ok.map(row=>filter(row,s=>s.step.startsWith('live-warm-')&&s.action==='document_read')/warmReads)),
      warmCalls:stats(ok.map(row=>row.steps.filter(s=>s.step.startsWith('live-warm-')&&s.action==='document_read').length))
    }:{}),
    firstAuthorized:stats(ok.map(row=>row.group==='A-01'?row.checks.first:undefined)),
    saveAndValidate:stats(ok.map(row=>row.checks?.saveAndValidate)),
    retryAndReview:stats(ok.map(row=>row.group==='A-09'?row.checks.elapsed:undefined)),
    totalReadMs:cost('document_read'),totalEditMs:cost('document_edit'),totalSaveMs:cost('document_save'),
    totalImageMs:cost('document_render'),
    ...(query?{totalResourceMs:cost('document.resource'),
      totalResourceDigestMs:cost('resource-digest'),
      totalSuccessfulReadMs:stats(ok.map(row=>filter(row,s=>readAction(s)&&!s.rejected))),
      totalSuccessfulReadBytes:stats(ok.map(row=>sum(row.steps.filter(s=>readAction(s)&&!s.rejected),'replyBytes'))),
      successfulLiveReadMs:stats(ok.map(row=>filter(row,s=>s.step==='live-first'&&readAction(s)&&!s.rejected))),
      ...(warmReads?{warmSuccessfulReadMs:stats(ok.map(row=>filter(row,s=>s.step.startsWith('live-warm-')&&readAction(s)&&!s.rejected)/warmReads))}:{}),
    }:{}),rssPeak:stats(ok.map(r=>r.rssPeak)),calls:stats(ok.map(r=>r.steps.length)),
    replyBytes:stats(ok.map(r=>sum(r.steps,'replyBytes'))),detailBytes:stats(ok.map(r=>sum(r.steps,'detailBytes'))),
    toolCalls:stats(ok.map(r=>r.steps.filter(s=>s.action.startsWith('document_')).length)),
    ...(ok[0]?.checks?.opsPerSecond?{operationsPerSecond:stats(ok.map(r=>r.checks.opsPerSecond))}:{}),
    slowestTask:slow?{round:slow.round,trace:slow.trace,ms:round(taskMs(slow))}:null,
    slowestAction:slowStep?{step:slowStep.step,action:slowStep.action,label:slowStep.label,ms:round(slowStep.ms),
      trace:ok.find(row=>row.steps.includes(slowStep)).trace}:null,
    stages,
  };
}
const scenarios=[];
for(const [name,rows] of by(all,scenario)){
  const result={name};
  const grouped=by(rows,row=>row.version);
  for(const version of versions){
    const data=grouped.get(version)??[];
    assert.deepEqual(times(data.map(r=>r.round)),Array.from({length:rounds},(_,i)=>i+1),name+' incomplete repetitions');
    result[version]=summarize(data);
  }
  const paired=[],repeated=[],readTotal=[],warm=[];
  for(let i=1;i<=rounds;i++){
    const pair=versions.map(key=>rows.find(r=>r.round===i&&r.version===key));
    if(pair.every(r=>r?.ok)){
      paired.push(taskMs(pair[1])-taskMs(pair[0]));
      if(pair[0].group.startsWith('Q-')){
        const requestTime=(row,f)=>sum(row.steps.filter(s=>!s.rejected&&f(s)),'ms');
        const live=s=>s.step==='live-repeat';
        const read=readAction;
        repeated.push(requestTime(pair[1],live)-requestTime(pair[0],live));
        if(warmReads){
          const batch=s=>s.step.startsWith('live-warm-')&&s.action==='document_read';
          for(const row of pair)assert.equal(new Set(row.steps.filter(batch).map(s=>s.step)).size,warmReads);
          warm.push((requestTime(pair[1],batch)-requestTime(pair[0],batch))/warmReads);
        }
        readTotal.push(requestTime(pair[1],read)-requestTime(pair[0],read));
      }
    }
  }
  const before=result.baseline.task.p50,after=result.candidate.task.p50;
  result.taskChangePercent=before&&after?round(100*(after-before)/before):null;
  result.deltaMs=stats(paired);result.fasterPairs=paired.filter(x=>x<0).length;
  if(repeated.length){
    result.repeatDeltaMs=stats(repeated);
    result.repeatFasterPairs=repeated.filter(x=>x<0).length;
    result.readDeltaMs=stats(readTotal);
    result.readFasterPairs=readTotal.filter(x=>x<0).length;
    if(warm.length){
      result.warmDeltaMs=stats(warm);
      result.warmFasterPairs=warm.filter(x=>x<0).length;
    }
  }
  scenarios.push(result);
}
scenarios.sort((a,b)=>a.name.localeCompare(b.name));
const workers=source.flatMap(group=>group.workers);
const summary={runs:source.map(b=>b.run.started),rounds,versions:source[0].run.versions,
  count:all.length,passed:all.filter(r=>r.ok).length,failed:all.filter(r=>!r.ok).length,
  cancellations:workers.filter(r=>r.signal).length+desktopRows.filter(r=>r.signal).length,
  timeouts:workers.filter(r=>r.error).map(r=>r.error),scenarios};
assert.equal(scenarios.length,subset?Number(args[3]):uiOnly?1:89);
mkdirSync(output,{recursive:true});
const pack=(name,data)=>{
  const bytes=gzipSync(JSON.stringify(data)+'\n',{level:9});
  writeFileSync(join(output,name+'.json.gz'),bytes);
  return {name,bytes:bytes.length,sha256:createHash('sha256').update(bytes).digest('hex')};
};
const files=[pack('perf-agent-raw',raw),pack('perf-agent-stages',summary)];
if(diagnostic){
  const info=read(diagnostic,'run.json'),workers=read(diagnostic,'children.json');
  assert(info.diagnostic);assert.equal(info.editSequence??4,source[0].run.editSequence??4);assert.deepEqual(info.manifest,manifest);assert.deepEqual(info.versions,source[0].run.versions);
  const traces=readFileSync(join(diagnostic,'trace.jsonl'),'utf8').trim().split('\n').map(line=>JSON.parse(line));
  const rows=traces.filter(r=>r.ok);
  if(info.probeModelBytes){
    for(const row of rows){
      assert.equal(row.group,'Q-12');
      const opened=row.steps.find(s=>s.action==='document.open');
      assert.equal(opened.probes['archive.materializedMediaBytes'].calls,888+9590);
      const metadata=row.steps.filter(s=>s.label==='model3d');
      assert(metadata.length>0);
      const bytes=s=>s.probes['resourceBytes.readPptxResourceBytes']?.calls??0;
      assert(metadata.every(s=>s.action==='document_read'&&s.assetBytes===0&&bytes(s)===0));
      const reads=row.steps.filter(s=>s.action==='native-resource');
      assert.equal(reads.length,2*metadata.length);
      assert(reads.every(s=>bytes(s)>0&&s.assetBytes===(s.label==='model'?888:9590)));
    }
  }
  if(subset){
    assert.equal(rows.length,scenarios.length*2);assert.equal(rows.length,traces.length);
    assert(workers.length===2&&workers.every(r=>r.code===0));
    for(const version of versions){
      const names=rows.filter(r=>r.version===version).map(scenario).sort();
      assert.deepEqual(names,scenarios.map(s=>s.name).sort());
    }
  }else{
    assert(rows.length===112&&traces.length===112&&workers.every(r=>r.code===0));
    for(const version of versions){
      const versionRows=rows.filter(row=>row.version===version);
      assert.equal(versionRows.length,56);
      const page=versionRows.find(row=>row.group==='Q-28');
      const compiled=versionRows.find(row=>row.group==='A-08');
      const chart=versionRows.find(row=>row.group==='Q-04');
      assert(page.steps.some(s=>s.probes['pageInspection.encode']&&s.probes['pageRaster.renderPage']));
      assert(compiled.steps.some(s=>s.probes['package.compilePptxArchive']&&s.probes['documents.atomicWrite']));
      assert(chart.steps.some(s=>s.probes['archive.workbook']));
    }
  }
  files.push(pack('perf-agent-diagnostics',{run:info,workers,traces}));
}
const compact={...summary,...(raw.turns?{coordinated:true,pairedEdits:!!source[0].run.pairedEdits}:{}),
  ...(source[0].run.saveRace?{saveRace:true}:{}),...(source[0].run.streamImages?{streamImages:true}:{}),...(warmReads?{warmReads}:{}),files,scenarios:scenarios.map(s=>{
  const record={name:s.name,taskChangePercent:s.taskChangePercent,deltaMs:s.deltaMs,fasterPairs:s.fasterPairs};
  if(s.repeatDeltaMs)Object.assign(record,{repeatDeltaMs:s.repeatDeltaMs,repeatFasterPairs:s.repeatFasterPairs,
    readDeltaMs:s.readDeltaMs,readFasterPairs:s.readFasterPairs});
  if(s.warmDeltaMs)Object.assign(record,{warmDeltaMs:s.warmDeltaMs,warmFasterPairs:s.warmFasterPairs});
  for(const key of versions){
    const {passed,failed,task,rssPeak,slowestTask,expectedRejections,perWarmPass,warmCalls}=s[key];
    record[key]={passed,failed,task,rssPeak:rssPeak.max,slowestTask,expectedRejections,perWarmPass,warmCalls};
  }
  return record;
})};
writeFileSync(join(output,'perf-agent-summary.json'),JSON.stringify(compact,null,2)+'\n');
console.log('paired',scenarios.length,'cases',summary.count,'passed',summary.passed,'failed',summary.failed,files);
if(summary.failed||summary.timeouts.length||summary.cancellations)process.exitCode=1;
