// Usage: node scripts/summarize-pptx-render-performance.mjs OUT R R_PROBES ABORT.jsonl LEASE.json UI...
// The UI folders can include failed rounds and corrected reruns. Do not
// overwrite the failure denominator or pool timings with altered outcomes.
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {gzipSync} from 'node:zlib';
const [out,real,detail,abort,lease,...batches]=process.argv.slice(2);
const read=path=>JSON.parse(readFileSync(path,'utf8'));
const rows=path=>readFileSync(path,'utf8').trim().split('\n').map(s=>JSON.parse(s));
const render=path=>({run:read(join(path,'render-run.json')),rows:rows(join(path,'render-trials.jsonl'))});
const engine=render(real),probes=render(detail);
assert(!engine.run.diagnostic&&probes.run.diagnostic);assert.deepEqual(engine.run.variants,probes.run.variants);
const baseline=engine.run.variants[0].lock;
function compareImages(rows){
  let count=0;
  for(const row of rows.filter(r=>r.version==='baseline'&&r.ok)){
    const updated=rows.find(r=>r.version==='candidate'&&r.key===row.key&&r.variant===row.variant&&r.round===row.round);
    if(!updated?.ok)continue;
    assert.equal(row.input,updated.input);
    assert.equal(row.steps.length,updated.steps.length);
    for(const [i,stage] of row.steps.entries()){
      for(const field of ['action','page','width','slideId','layout','fonts','sha','incomplete','failures'])
        assert.deepEqual(stage[field],updated.steps[i][field],row.key+'/'+stage.action+'/'+field);
      if(stage.sha)count++;
    }
  }
  return count;
}
const measuredImages=compareImages(engine.rows);
const probeImages=compareImages(probes.rows);
const extraDiagnostic=process.env.PPTX_FONT_CONTROL?render(process.env.PPTX_FONT_CONTROL):undefined;
if(extraDiagnostic){
  assert(!extraDiagnostic.run.diagnostic);
  assert.equal(extraDiagnostic.run.variants[1].lock,engine.run.variants[1].lock);
}
const repeated=process.env.PPTX_RENDER_REPEATS?render(process.env.PPTX_RENDER_REPEATS):undefined;
if(repeated){
  assert(!repeated.run.diagnostic);
  assert.deepEqual(repeated.run.variants,engine.run.variants);
}
const corrected=process.env.PPTX_TABLE_CONTROL?render(process.env.PPTX_TABLE_CONTROL):undefined;
const correctedDetail=process.env.PPTX_TABLE_DETAIL?render(process.env.PPTX_TABLE_DETAIL):undefined;
if(corrected){
  assert(!corrected.run.diagnostic&&correctedDetail.run.diagnostic);
  assert.equal(corrected.run.variants[0].lock,baseline);
  assert.deepEqual(corrected.run.variants,correctedDetail.run.variants);
}
const targeted=(process.env.PPTX_RENDER_TARGETS??'').split(',').filter(Boolean).map(folder=>{
  const normal=render(folder),detail=render(folder+'Diag');
  assert.equal(normal.run.variants[0].lock,baseline);
  assert.deepEqual(normal.run.variants,detail.run.variants);
  assert(!normal.run.diagnostic&&detail.run.diagnostic);
  return {normal,detail,build:normal.run.variants[1].lock.slice(0,12),
    pairs:compareImages(normal.rows),probePairs:compareImages(detail.rows)};
});
const direct=process.env.PPTX_RENDER_EDITS?read(process.env.PPTX_RENDER_EDITS):[];
for(const row of direct){
  if(row.version==='baseline')assert.equal(row.lock,baseline);
  const other=direct.find(r=>r.version!==row.version&&r.round===row.round&&r.name===row.name);
  assert.equal(other?.input,row.input);
  if(!row.ok||!other.ok)continue;
  for(const action of ['before','after','undo-draw','redo-draw','cold']){
    assert.equal(row.steps.find(s=>s.action===action).sha,other.steps.find(s=>s.action===action).sha);
  }
}
const directPair=(process.env.PPTX_DIAGRAM_PAIR??'').split(',').filter(Boolean).flatMap(path=>{
  const list=read(path);
  const target=list.find(row=>row.version==='candidate').lock;
  return list.map(row=>({...row,comparison:target.slice(0,12)}));
});
for(const row of directPair){
  const other=directPair.find(r=>r.comparison===row.comparison&&r.version!==row.version&&r.round===row.round&&r.name===row.name);
  assert.equal(row.input,other?.input);
  assert.notEqual(row.lock,other.lock);
  if(!row.ok||!other.ok)continue;
  assert.deepEqual(row.steps.filter(s=>s.sha).map(s=>[s.action,s.sha,s.layout]),
    other.steps.filter(s=>s.sha).map(s=>[s.action,s.sha,s.layout]));
  assert.equal(row.image,other.image);
}
const cancel=rows(abort),safety=read(lease);
const desktop=batches.map(path=>{
  const batch=read(join(path,'ui-runs.json'));
  for(const run of batch.runs){
    run.resources=read(join(path,run.id,'resources.json'));
    if(!run.timedOut)run.rawTrace=read(join(path,run.id,'trace.json'));
    if(run.phase==='before')assert.equal(run.fingerprint,baseline);
  }
  return batch;
});
const raw={units:{time:'ms',memory:'bytes except *KiB, *KB',epoch:'performance.timeOrigin+performance.now() for UI, relative for native'},
  engine,probes,cancel,safety,desktop,fontControl:extraDiagnostic,repeated,corrected,correctedDetail,targeted,direct,directPair};
function group(list,fn){
  const g={};
  for(const row of list)(g[fn(row)]??=[]).push(row);
  return g;
}
const round=value=>Number(value.toFixed(4));
function distribution(values){
  const a=values.filter(Number.isFinite).sort((x,y)=>x-y);
  if(!a.length)return null;
  const mid=x=>(x[(x.length-1)>>1]+x[x.length>>1])/2;
  const median=mid(a),mad=mid(a.map(n=>Math.abs(n-median)).sort((x,y)=>x-y));
  return {n:a.length,min:round(a[0]),p50:round(median),max:round(a.at(-1)),mad:round(mad)};
}
function summary(list){
  const valid=list.filter(s=>s.ok);
  const slow=valid.toSorted((a,b)=>b.ms-a.ms)[0];
  const stages=group(valid.flatMap(s=>s.steps.filter(stage=>stage.ok)),s=>[s.label??s.action,s.phase,s.tag].filter(Boolean).join('/'));
  const measure=fn=>distribution(valid.map(fn));
  const extra={
    editAndRefresh:measure(r=>{
      if(!['R-04','R-05','R-06','R-07','R-08','R-09','R-10'].includes(r.id)||r.variant==='table-dependency')return;
      const steps=r.steps.filter(s=>!['open','close','cold','warm','before','read-source','redraw-area','hit','layout'].includes(s.action));
      if(!steps.some(s=>s.sha)||steps.some(s=>s.incomplete))return;
      return steps.reduce((ms,s)=>ms+s.ms,0);
    }),
    completeUncachedDraws:measure(r=>{
      const draws=r.steps.filter(s=>s.action&&s.sha&&s.incomplete===false&&!s.hits);
      return draws.length?draws.reduce((ms,s)=>ms+s.ms,0):undefined;
    }),
    completeAfterChange:measure(r=>{
      const draws=r.steps.filter(s=>s.sha&&!s.incomplete&&['review','inherited','after','changed','repaint','child-rotated','replace-fallback'].includes(s.action));
      return draws.length?draws.reduce((ms,s)=>ms+s.ms,0):undefined;
    }),
    startToFirstFrame:measure(r=>{const s=r.steps.find(t=>t.label==='editor-to-show');return s?.frame-s?.start}),
    unrelatedPages:measure(r=>r.key==='P120'?r.steps.filter(t=>t.action==='inherited'&&r.checks.unrelated.includes(t.page)).reduce((a,t)=>a+t.ms,0):null),
    hostRssAtEnd:measure(r=>r.inventory?.at(-1)?.host.rss),
    hostHeapAtEnd:measure(r=>r.inventory?.at(-1)?.host.heapUsed),
    hostExternalAtEnd:measure(r=>r.inventory?.at(-1)?.host.external),
    rendererHeapAtEnd:measure(r=>r.inventory?.at(-1)?.renderer?.usedSize),
    openB300Again:measure(r=>r.scenario.startsWith('renderClose:')?
      r.steps.find(s=>s.label==='additional-open'&&s.name===r.name)?.ms:undefined),
    openP046Again:measure(r=>r.scenario.startsWith('renderClose:')?
      r.steps.filter(s=>s.label==='additional-open'&&s.name.startsWith('pptx-01-')).at(1)?.ms:undefined),
    openP115Again:measure(r=>r.scenario.startsWith('renderClose:')?
      r.steps.filter(s=>s.label==='additional-open'&&s.name.startsWith('pptx-70-')).at(1)?.ms:undefined),
    remainingActive:measure(r=>r.inventory?.at(-1)?.active.length),
    remainingParts:measure(r=>r.inventory?.at(-1)?.active.reduce((a,t)=>a+t.retained.parts,0)),
    skippedCues:measure(r=>r.omittedCues),
    slowFrames:measure(r=>r.motion?.events.filter((e,i,a)=>i&&e.at-a[i-1].at>25).length),
    longestFrame:measure(r=>r.motion?Math.max(0,...r.motion.events.slice(1).map((e,i)=>e.at-r.motion.events[i].at)):undefined),
    returnedWrongTab:measure(r=>r.scenario.startsWith('renderCancel:')?r.steps.filter(s=>s.correct===false).length:null),
    avOffset:measure(r=>r.media?.firstAvMs),avDrift:measure(r=>r.media?.peakDriftMs),
  };
  const timing=valid.flatMap(r=>r.motion?.animations.filter(e=>e.finish&&(e.mode||e.shape))??[]);
  if(timing.length)extra.presentationSkew=distribution(timing.map(a=>a.finish-a.first-a.duration));
  return {trials:list.length,successful:valid.length,failures:list.filter(r=>!r.ok&&!r.unsupported).length,timeout:list.filter(r=>r.timedOut).length,
    ...(list.some(r=>r.unsupported)?{unsupported:list.filter(r=>r.unsupported).length}:{}),
    slowest:slow?.trace,ms:measure(r=>r.ms),peakBytes:measure(r=>r.peak),inputs:[...new Set(list.map(r=>r.input??r.source))],
    builds:[...new Set(list.map(r=>r.lock??r.fingerprint))],
    stages:Object.fromEntries(Object.entries(stages).map(([k,v])=>[k,distribution(v.map(s=>s.ms))])),
    extra:Object.fromEntries(Object.entries(extra).filter(([,v])=>v))};
}
const indexed=[
  ...engine.rows.map((row,i)=>({...row,scenario:[row.id,row.key,row.variant].join('/'),side:row.version==='candidate'?'after':'before',
    ms:row.wall,peak:row.rssPeak,trace:['engine','rows',i]})),
  ...(extraDiagnostic?.rows??[]).map((row,i)=>({...row,scenario:['fontControl',row.id,row.key,row.variant].join('/'),
    side:row.version==='candidate'?'after':'before',ms:row.wall,peak:row.rssPeak,trace:['fontControl','rows',i]})),
  ...(repeated?.rows??[]).map((row,i)=>({...row,scenario:['repeat',row.id,row.key,row.variant].join('/'),
    side:row.version==='candidate'?'after':'before',ms:row.wall,peak:row.rssPeak,trace:['repeated','rows',i]})),
  ...(corrected?.rows??[]).map((row,i)=>({...row,scenario:['corrected',row.id,row.key,row.variant].join('/'),
    side:row.version==='candidate'?'after':'before',ms:row.wall,peak:row.rssPeak,trace:['corrected','rows',i]})),
  ...targeted.flatMap(({normal,build},index)=>normal.rows.map((row,i)=>({...row,
    scenario:[build,row.id,row.key,row.variant].join('/'),side:row.version==='candidate'?'after':'before',
    ms:row.wall,peak:row.rssPeak,trace:['targeted',index,'normal','rows',i]}))),
  ...direct.map((row,i)=>({...row,scenario:'direct/'+row.name,input:row.input,trace:['direct',i],
    steps:row.steps.map(s=>({...s,ok:!!row.ok})),side:row.version==='candidate'?'after':'before'})),
  ...directPair.map((row,i)=>({...row,scenario:'directPair/'+row.comparison+'/'+row.name,input:row.input,trace:['directPair',i],
    steps:row.steps.map(s=>({...s,ok:!!row.ok})),side:row.version==='candidate'?'after':'before'})),
  ...desktop.flatMap((batch,i)=>batch.runs.map((row,j)=>({...row,
    scenario:row.job+(['renderPrint','renderClose'].includes(row.scenario)?'/'+batch.runs.find(r=>r.phase==='after').fingerprint.slice(0,8):''),
    side:row.phase,ms:row.elapsedMs,
    peak:row.peakTreeKiB*1024,trace:['desktop',i,'runs',j]}))),
  ...cancel.map((row,i)=>({...row,scenario:'E-07/native/'+row.phase,side:row.version,
    ms:row.usable-row.requested,peak:Math.max(...Object.values(row.memory).map(x=>x.rss)),trace:['cancel',i],
    steps:[{ok:row.ok,label:'abort',ms:row.stopped-row.requested},{ok:row.ok,label:'next',ms:row.usable-row.switch}]}))
];
const report={notes:'Times are ms, MAD is median absolute deviation. Native peaks sampled in-process, desktop peaks include child processes, abort samples at phase boundaries. No shared percentile above p50. Full motion and cancellation timings with different outcomes are not speed comparisons.',
  counts:{measuredImages,probeImages,
    targeted:targeted.map(t=>({build:t.build,normal:t.normal.rows.length,detail:t.detail.rows.length,pairs:t.pairs,probePairs:t.probePairs})),
    directPair:{total:directPair.length,success:directPair.filter(r=>r.ok).length},
    direct:{total:direct.length,success:direct.filter(r=>r.ok).length,unsupported:direct.filter(r=>r.unsupported).length},corrected:corrected?.rows.length,
    correctedImages:corrected?compareImages(corrected.rows):undefined,
    correctedDetail:correctedDetail?.rows.length,correctedDetailImages:correctedDetail?compareImages(correctedDetail.rows):undefined,
    repeated:repeated?.rows.length,repeatedImages:repeated?compareImages(repeated.rows):undefined,fontControl:extraDiagnostic?.rows.length,fontControlImages:extraDiagnostic?compareImages(extraDiagnostic.rows):undefined,engine:engine.rows.length,diagnostic:probes.rows.length,cancel:cancel.length,safety:safety.checks.length,
    desktop:desktop.reduce((n,batch)=>n+batch.runs.length,0)},
  scenarios:{}};
for(const [name,list] of Object.entries(group(indexed,r=>r.scenario))){
  const items=group(list,r=>r.side);
  assert(items.before?.length&&items.after?.length,name);
  const before=summary(items.before),after=summary(items.after);
  assert.deepEqual(before.inputs,after.inputs,name);
  report.scenarios[name]={before,after};
}
mkdirSync(out,{recursive:true});
writeFileSync(join(out,'perf-render-raw.json.gz'),gzipSync(JSON.stringify(raw)+'\n',{level:9}));
writeFileSync(join(out,'perf-render-summary.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.counts,Object.keys(report.scenarios).length);
