// Independent pairs from scripts/check-pptx-{page-plan,projection,workbook}-stages.
// The independent unit is a worker. A stage's 32, 64 or 128 repeated calls
// form a single observation in that worker.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,basename} from 'node:path';
import {createHash} from 'node:crypto';
import {gzipSync} from 'node:zlib';

const [out,...inputs]=process.argv.slice(2);
assert(out&&inputs.length,'Expected output directory and at least one native stage JSON');
const median=values=>{
  const sorted=values.toSorted((a,b)=>a-b);
  return (sorted[(sorted.length-1)>>1]+sorted[sorted.length>>1])/2;
};
const stats=values=>{
  const p50=median(values);
  return {n:values.length,p50,max:Math.max(...values),mad:median(values.map(v=>Math.abs(v-p50)))};
};
const sides=['baseline','candidate'];
const raw={},rows=[];
for(const path of inputs){
  const name=basename(path);
  assert(!Object.hasOwn(raw,name),'Repeated name '+name);
  const data=raw[name]=JSON.parse(readFileSync(path,'utf8'));
  assert(data.rounds.length>0);
  const first=data.rounds[0];
  const builds=sides.map(v=>first[v].lock);
  assert.notEqual(builds[0],builds[1]);
  for(const [sample,file]of Object.entries(first.baseline.files)){
    const labels=new Set(Object.keys(file));
    const metrics=Object.keys(file).filter(k=>Array.isArray(file[k]));
    assert(metrics.length>0&&file.input);
    for(const [i,run]of data.rounds.entries()){
      assert.equal(run.round,i+1);
      for(const [side,variant] of sides.entries()){
        assert.equal(run[variant].lock,builds[side]);
        const actual=run[variant].files[sample];
        assert.deepEqual(new Set(Object.keys(actual)),labels);
        for(const key of labels){
          if(!metrics.includes(key)){assert.equal(actual[key],file[key]);continue}
          assert.equal(actual[key].length,file[key].length);
          assert(actual[key].length&&actual[key].every(ms=>Number.isFinite(ms)&&ms>=0));
        }
      }
    }
    for(const metric of metrics) {
      const columns=sides.map(side=>data.rounds.map(pair=>pair[side].files[sample][metric].reduce((a,b)=>a+b,0)));
      const [a,b]=columns,delta=b.map((n,i)=>n-a[i]);
      rows.push({name,builds,sample,source:file.input,metric,repeat:file[metric].length,
        baseline:stats(a),candidate:stats(b),pairedDelta:stats(delta),decreased:delta.filter(v=>v<0).length,
        slowestRound:columns.map(values=>values.indexOf(Math.max(...values))+1)});
    }
  }
}
mkdirSync(out,{recursive:true});
const file='native-stages.json.gz',contents=gzipSync(JSON.stringify(raw));
writeFileSync(join(out,file),contents);
const reference={file,sha256:createHash('sha256').update(contents).digest('hex')};
writeFileSync(join(out,'native-stats.json'),JSON.stringify({units:'ms per group',reference,rows},null,2)+'\n');
console.log(rows.length,'paired metrics across',inputs.length,'scenarios');
