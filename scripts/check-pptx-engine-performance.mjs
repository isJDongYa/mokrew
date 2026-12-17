// Independent engine trials. Use paths to two immutable built trees and one fixed input set.
import { spawnSync } from 'node:child_process';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { cpus, release, platform } from 'node:os';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';

const [baseline,candidate,fixtures,derived,output,pattern='.',sequence='ABBAABBA'] = process.argv.slice(2);
if (!output || !/^[AB]+$/.test(sequence))
  throw Error('Usage: node scripts/check-pptx-engine-performance.mjs baseline tree fixtures derived output [filter] [sequence]');
const builds = {A:resolve(baseline),B:resolve(candidate)};
const runtime = {platform:platform(),release:release(),processor:cpus()[0].model,node:process.version,
  builds:Object.fromEntries(Object.entries(builds).map(([k,path])=>[k,readFileSync(join(path,'tree-lock.sha256'),'utf8').trim()]))};
const samples = {
  P046:'pptx-01-operations-briefing.pptx',P085:'pptx-38-interleaved-dispatch.pptx',
  P097:'pptx-50-mtx-compressed-embedded-font.pptx',P101:'pptx-55-audio-video-captions.pptx',
  P115:'pptx-70-large-composite-geometry.pptx',P126:'pptx-81-reusable-survey-prism-model.pptx',
  P123:'pptx-78-narration-and-saved-timings.pptx',
  P137:'regressions/chart-ownership/pptx-07-shared-chart-part.pptx',
  P138:'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx',
  P151:'regressions/parser-source/pptx-36-dangling-slide-target.pptx',
  P153:'regressions/parser-source/pptx-36-truncated-package.pptx',
};
const filter=new RegExp(pattern);
const selected=[
  ...Object.keys(samples).map(id=>[id,resolve(fixtures,samples[id])]),
  ...[30,100,300].map(n=>['B'+n,resolve(derived,'B'+n+'.pptx')]),
].filter(([id])=>filter.test(id));
assert.ok(selected.length);
const folder=resolve(output);
mkdirSync(folder,{recursive:true});
const worker=fileURLToPath(new URL('./pptx-engine-trial.mjs',import.meta.url));
const hash=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const runs=[];
for (const [id,file] of selected) {
  // Keep both versions' first read out of the driver's hash check.
  let firstHash;
  const counts={A:0,B:0};
  for(const [index,key] of [...sequence].entries()){
    const order=counts[key]++%2?'full':'incremental';
    const stem=join(folder,id+'-'+index+'-'+key);
    const result=spawnSync(process.execPath,['--expose-gc',worker,builds[key],file,id,stem,order,
      resolve(fixtures,samples.P046)],{encoding:'utf8',timeout:180_000,maxBuffer:4_194_304});
    const trial={id,index,key,order,status:result.status,signal:result.signal};
    if (result.error || result.status!==0) trial.error=String(result.error??result.stderr).slice(-1500);
    try { trial.row=JSON.parse(readFileSync(stem+'.json','utf8')); }
    catch { trial.error??='Worker did not return a measurement'; }
    if(trial.row?.sha256){
      firstHash??=trial.row.sha256;
      assert.equal(trial.row.sha256,firstHash);
    }
    runs.push(trial);
    console.log(id,index,key,trial.error?.slice(0,180)??'ok',trial.row?.elapsed);
    writeFileSync(join(folder,'summary.json'),JSON.stringify({runtime,sequence,pattern,runs}));
  }
  assert.equal(hash(file),firstHash);
}
if(runs.some(r=>r.error)) process.exitCode=1;
