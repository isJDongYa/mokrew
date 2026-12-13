// Pair local runs of measure-docx-core.mjs. Pass the output JSON path,
// paper-input-latency.json, then pairs of old/new measurements.json paths.
import assert from 'node:assert/strict';
import { readFileSync,writeFileSync } from 'node:fs';
import { resolve } from 'node:path';

const [, ,target,desktop,...files]=process.argv;
if(!target||!desktop||files.length<2||files.length%2)
  throw new Error('Expected output, desktop metrics and one or more reference/current pairs');
const read=name=>JSON.parse(readFileSync(name,'utf8'));
const old=[],current=[];
for(const [i,path] of files.entries())(i%2?current:old).push(read(path));
const {machine,results}=old[0];
function summary(values){
  assert.ok(values.length && values.every(n=>Number.isFinite(n)&&n>=0));
  const ordered=[...values].sort((a,b)=>a-b);
  const m=ordered.length>>1;
  return {n:ordered.length,median:ordered.length%2?ordered[m]:(ordered[m-1]+ordered[m])/2,
    p95:ordered[Math.ceil(ordered.length*.95)-1]};
}
function stages(batch,i,phase){
  const samples=batch.flatMap(r=>r.results[i].raw.filter(row=>row.phase===phase));
  const stats=summary(samples.map(row=>row.ms));
  return {...stats,peakKiB:Math.max(...samples.map(s=>s.peakKiB)),
    perRunP95:summary(batch.map(r=>r.results[i].phases[phase].p95))};
}
for(const batch of [old,current]){
  for(const row of batch){
    assert.deepEqual(row.machine,machine);
    assert.equal(row.buildHash,batch[0].buildHash);
    assert.equal(row.results.length,results.length);
    assert.deepEqual(row.violations,[]);
  }
}
const reports=results.map((ref,i)=>{
  const phases={};
  let firstHigherMedian=null;
  for(const run of [...old,...current]){
    const r=run.results[i];
    for(const field of ['sourceHash','name','outputHash'])assert.equal(r[field],ref[field],ref.name+' '+field);
    assert.deepEqual(Object.keys(r.phases),Object.keys(ref.phases));
  }
  for(const phase of Object.keys(ref.phases)){
    const before=stages(old,i,phase),after=stages(current,i,phase);
    const ratio=after.perRunP95.median/before.perRunP95.median;
    phases[phase]={before,after,ratio};
    if(ratio>1)firstHigherMedian??=phase;
  }
  const {paragraphs,rows,imageBytes,fonts}=current[0].results[i];
  return {name:ref.name,sourceHash:ref.sourceHash,outputHash:ref.outputHash,
    corpus:{paragraphs,rows,imageBytes,fonts},phases,firstHigherMedian};
});
const ui=read(desktop);
const entry=reports.find(r=>r.name===ui.fixture);
assert.ok(entry);
const {firstPage,editable,stablePages,pages}=ui.open;
assert.ok(firstPage>0 && firstPage<=editable && editable<=stablePages);
assert.ok(ui.readMs>=0 && ui.saveMs>0);
entry.desktop={source:resolve(desktop),pages,openToFirstPage:firstPage,openToEditable:editable,openToStablePages:stablePages,
  agentRead:ui.readMs,save:ui.saveMs,mutation:summary(ui.samples.map(r=>r.elapsedMs)),frame:summary(ui.samples.map(r=>r.frameMs))};
// Opt-in budgets for this local workstation. Use the median of paired run P95s
// to avoid deciding a sub-millisecond regression on one GC or scheduler pause.
const enforce=process.env.MOKREW_DOCX_ENFORCE_LOCAL_BUDGET==='1';
const budget={enforce,minimumRuns:5,editP95ms:0.15,editRatio:1.25,frameP95ms:80};
const violations=[];
if(enforce){
  if(current.length<budget.minimumRuns||old[0].buildHash===current[0].buildHash)
    throw new Error('Require five runs each of distinct baseline and candidate builds');
  for(const [i,r] of reports.entries()){
    const edit=r.phases.edit;
    const measured=edit.after.perRunP95.median;
    assert.ok(edit.before.perRunP95.median>0&&Number.isFinite(edit.ratio));
    const worst=current.flatMap(v=>v.results[i].raw).filter(e=>e.phase==='edit').sort((a,b)=>b.ms-a.ms)[0];
    if(measured>budget.editP95ms||edit.ratio>budget.editRatio)
      violations.push({name:r.name,phase:'edit',measured,ratio:edit.ratio,worst});
  }
  if(entry.desktop.frame.p95>budget.frameP95ms)
    violations.push({name:entry.name,phase:'frame',measured:entry.desktop.frame.p95,source:resolve(desktop)});
}
const report={machine,unit:'ms',budget,violations,runs:current.length,old:old[0].buildHash,current:current[0].buildHash,
  raw:files.map(f=>resolve(f)),reports};
writeFileSync(target,JSON.stringify(report,null,2));
if(violations.length){console.error('DOCX performance budget exceeded',violations);process.exitCode=1}
for(const r of reports)console.log(r.name,'edit ratio',r.phases.edit.ratio.toFixed(3),'first higher phase',r.firstHigherMedian);
