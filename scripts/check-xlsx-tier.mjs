// Local and CI share executable gates. Never pretend the private corpus
// or a desktop program was available on a hosted runner.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';

const [tier='core',target='dist/test-results/xlsx-engine']=process.argv.slice(2);
assert.ok(['core','extended','release'].includes(tier));
const out=resolve(target);
mkdirSync(out,{recursive:true});
function run(args,log) {
  const result=spawnSync(process.execPath,args,{encoding:'utf8',maxBuffer:16*1024*1024,env:{...process.env,XLSX_FAILURES:join(out,'repro')}});
  if(log) writeFileSync(join(out,log),result.stdout??'');
  if(result.status!==0)throw result.error??new Error(args.join(' ')+'\n'+result.stdout+'\n'+result.stderr);
  return result.stdout;
}
run(['scripts/check-xlsx-layer-dependencies.mjs'],'tiers-layers.log');
const cases='^K(002|008|022|028|032|035|049|050 each|051|058|059|061|071|082|084|099|106 drawing|137) ';
const core=run(['--test-name-pattern='+cases,'scripts/check-xlsx-core-properties.mjs'],'tiers-core.log');
assert.ok(Number(core.match(/ℹ pass (\d+)/u)?.[1])>=20);
console.log(core.trim().split('\n').slice(-8).join('\n'));
if(tier==='extended'){
  for(const sample of ['S1','S2','S3a','S4a','S8']){
    const row=JSON.parse(run(['--expose-gc','--max-old-space-size=4096','scripts/benchmark-xlsx-engine.mjs',sample,out,'ci'],'tiers-'+sample+'.json'));
    assert.ok(row.ok && row.compile>0 && row.reopen>0);
    if(row.hotCalculation) assert.equal(row.hotCalculation.evaluatedFormulas,1);
    console.log(sample,row.sha256,row.first100,row.compile);
  }
}
if(tier==='release'){
  if(!process.argv[3]) throw Error('Supply the release evidence directory');
  console.log(run(['scripts/validate-xlsx-engine.mjs',out]));
  const review=JSON.parse(readFileSync(join(out,'release-review.json'),'utf8'));
  const active=JSON.parse(readFileSync(join(out,'函数复算.json'),'utf8'));
  assert.deepEqual(review.wpsDifferences.slice().sort(),active.delta.map(row=>row[0]).sort());
  assert.ok(review.productVersion && review.reviewedBy && review.release && review.reason);
  if (process.env.GITHUB_REF_TYPE==='tag') assert.equal(review.release,process.env.GITHUB_REF_NAME);
  console.log('Release review:',review.release,review.productVersion);
}
