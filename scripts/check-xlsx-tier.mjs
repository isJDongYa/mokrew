/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
// Local and CI share executable gates. Never pretend the private corpus
// or a desktop program was available on a hosted runner.
import {validateXlsxCapture} from './xlsx-interop-gate.mjs';
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';

const [tier='core',target='dist/test-results/xlsx-engine']=process.argv.slice(2);
assert.ok(['core','extended','release'].includes(tier));
const out=resolve(target);
if(tier!=='release'){
  for(const marker of ['证据摘要.tsv','验收摘要.json','release-review.json'])
    assert.ok(!existsSync(join(out,marker)), 'Choose a new, unsealed report directory');
  mkdirSync(out,{recursive:true});
}
function run(args,log) {
  const result=spawnSync(process.execPath,args,{encoding:'utf8',maxBuffer:16*1024*1024,env:{...process.env,XLSX_FAILURES:join(out,'repro')}});
  if(log) writeFileSync(join(out,log),result.stdout??'');
  if(result.status!==0)throw result.error??new Error(args.join(' ')+'\n'+result.stdout+'\n'+result.stderr);
  return result.stdout;
}
// A release only consumes sealed files. In particular it never creates or
// rewrites logs, native workbooks or the proposed approval in that directory.
if(tier!=='release'){
  run(['scripts/check-xlsx-layer-dependencies.mjs'],'tiers-layers.log');
  console.log(run(['scripts/check-xlsx-function-matrix.mjs',join(out,'matrix')],'tiers-matrix.log').trim().split('\n').at(-1));
  run(['scripts/check-xlsx-regression.mjs',join(out,'matrix')],'tiers-regression.log');
  run(['scripts/check-xlsx-second-round.mjs'],'tiers-second.log');
  console.log(run(['scripts/check-xlsx-third-round.mjs',join(out,'third-round')],'tiers-third.log').trim());
  console.log(run(['scripts/check-xlsx-third-round-models.mjs',join(out,'third-round')],'tiers-models.log').trim());
  console.log(run(['scripts/check-xlsx-eleven.mjs',join(out,'eleven')],'tiers-eleven.log').trim());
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
}
if(tier==='release'){
  if(!process.argv[3]) throw Error('Supply the release evidence directory');
  console.log(run(['scripts/validate-xlsx-round-two.mjs',out,'--release']));
  if(!existsSync(join(out,'release-review.json')))throw Error('Missing independent approval file release-review.json');
  const review=JSON.parse(readFileSync(join(out,'release-review.json'),'utf8'));
  if(!process.env.XLSX_REVIEWED_BASELINE)throw Error('An independently reviewed External baseline is required');
  console.log(validateXlsxCapture(process.env.XLSX_REVIEWED_BASELINE,join(out,'本轮对照.json'),review));
  if (process.env.GITHUB_REF_TYPE==='tag') assert.equal(review.release,process.env.GITHUB_REF_NAME);
  if(!process.env.XLSX_K3_CAPTURE||!process.env.XLSX_K3_REVIEWED_BASELINE||!process.env.XLSX_K3_REVIEW)
    throw Error('Missing independent review for the third round External capture');
  const third=spawnSync('python3',['scripts/audit-xlsx-external.py',process.env.XLSX_K3_CAPTURE,'--release'],{encoding:'utf8'});
  if(third.status!==0)throw third.error??new Error(third.stderr);
  console.log(third.stdout);
  console.log('Release review:',review.release,review.productVersion);
}
