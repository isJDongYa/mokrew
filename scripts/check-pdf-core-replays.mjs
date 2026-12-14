import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {dirname,join} from 'node:path';
import {out,sample,sha,save} from './pdf-core-runtime.mjs';
import {fixture,standardFixture} from './pdf-core-standard-input.mjs';

test('PDF-K-230 every failure has an intact reference and a passing same-mode replay including every original input',()=>{
  const root=dirname(dirname(process.env.MOKREW_PDF_BUILD_RECORD));
  const python=process.env.MOKREW_PDF_VERIFY_PYTHON??'python3';
  execFileSync(python,['scripts/pdf-core-replays.py',root,out],{stdio:'inherit'});
  const report=JSON.parse(readFileSync(join(out,'replays.json')));
  const rejected=JSON.parse(readFileSync(join(out,'rejections.json')));
  assert.equal(rejected.length,10);
  assert.deepEqual(sample(fixture),standardFixture());
  for(const name of [fixture,'pdf-67-native-accessible-reading.pdf','pdf-84-tagged-and-ruled-table-conversion.pdf'])
    assert.equal(sha(sample(name)),report.minimum[sha('__echoink_document_fixtures__/pdf/'+name)]);
  for(const row of report.failures){
    assert.notEqual(row.exit,0);
    assert.equal(row.exitAfter,0);
    assert.equal(row.fixedBuild,report.build);
    assert.ok(Object.keys(row.expected).length>0);
  }
  const historical=report.failures.filter(row=>row.reference);
  assert.equal(historical.length,134);
  const untraced=historical.filter(row=>!Object.keys(row.recordedAtFailure).length);
  assert.equal(untraced.length,92);
  const overview={build:report.build,branches:Object.keys(report.latest).length,history:report.history,
    historical:historical.length,controlledOnly:untraced.length,failures:report.failures.length,
    replays:sha(readFileSync(join(out,'replays.json'))),rejected};
  save('overview',overview);
});
