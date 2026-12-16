// Reuse a paired engine run's immutable inputs and build identities for A07/A10.
// The caller supplies its isolated test1 root and lock port.
import assert from 'node:assert/strict';
import { closeSync,openSync,readFileSync,mkdirSync,writeFileSync,existsSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { resolve,join } from 'node:path';
const [old,next,measurements,destination]=process.argv.slice(2);
assert(process.env.MOKREW_TEST1_DIR&&process.env.MOKREW_TEST_RUNTIME_LOCK_PORT);
const run=JSON.parse(readFileSync(join(measurements,'run.json')));
const builds=[old,next].map((dir,i)=>({tree:resolve(dir),...run.versions[i]}));
const script=fileURLToPath(new URL('./check-desktop.mjs',import.meta.url));
const entries=[];
for(let round=1;round<=run.rounds;round++)for(const {tree,version,lock} of round%2===1?builds:[...builds].reverse()){
  assert.equal(readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),lock);
  const folder=resolve(destination,version+'-'+round);
  assert(!existsSync(folder));mkdirSync(folder,{recursive:true});
  const log=openSync(join(folder,'test.log'),'w');
  const child=spawnSync(process.execPath,[script,tree],{timeout:150000,stdio:['ignore',log,log],
    env:{...process.env,MOKREW_DOCUMENT_TREE:tree,MOKREW_PPTX_SCENARIO_ONLY:'1',MOKREW_PPTX_SCENARIO:'agentPerformance',
      MOKREW_CHECKLIST_SAVED:folder}});
  closeSync(log);
  const detail=join(folder,'agent-desktop.json');
  const trace=existsSync(detail)?JSON.parse(readFileSync(detail)):{};
  const ok=child.status===0&&trace.ok===true&&trace.build===lock&&trace.input===run.manifest.P046.hash
    &&trace.external===run.manifest.P047.hash;
  console.log(round,version,ok);
  entries.push({round,version,...trace,ok,code:child.status,signal:child.signal});
  writeFileSync(join(destination,'desktop.json'),JSON.stringify(entries,null,2)+'\n');
  if(!ok)process.exitCode=1;
}
