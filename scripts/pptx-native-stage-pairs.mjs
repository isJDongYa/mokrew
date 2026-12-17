// Alternate the first worker and keep both runtimes in separate processes.
// A repeated group is a single timing observation per worker.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

export function nativeStagePairs(script,metrics) {
  const [left,right,inputs,out]=process.argv.slice(2);
  assert(left&&right&&inputs&&out,'Usage: provide baseline and candidate trees, fixed input folder, and output JSON');
  const run=tree=>{
    const child=spawnSync(process.execPath,[fileURLToPath(script),'--worker',tree,inputs],{encoding:'utf8',timeout:180000});
    assert.equal(child.status,0,child.stderr);
    return {lock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),files:JSON.parse(child.stdout)};
  };
  const rounds=[];
  for(let i=0;i<6;i++){
    const [baseline,candidate]=i%2?[run(right),run(left)].reverse():[run(left),run(right)];
    assert.notEqual(baseline.lock,candidate.lock);
    assert.deepEqual(Object.keys(baseline.files),Object.keys(candidate.files));
    for(const [key,row]of Object.entries(baseline.files)){
      for(const metric of metrics){
        assert.notEqual(row[metric],undefined);
        assert.equal(row[metric],candidate.files[key][metric]);
      }
    }
    rounds.push({round:i+1,baseline,candidate});console.log('pair',i+1);
  }
  writeFileSync(out,JSON.stringify({node:process.version,rounds})+'\n');
}
