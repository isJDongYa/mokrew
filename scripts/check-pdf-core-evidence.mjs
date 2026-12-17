import {test} from 'node:test';
import {strict as assert} from 'node:assert';
import {dirname,join} from 'node:path';
import {readFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {out,sha,sample} from './pdf-core-runtime.mjs';

test('PDF-K-221/230 missing branch, changed artifact, altered input or command and different builds reopen acceptance',()=>{
  const root=dirname(dirname(process.env.MOKREW_PDF_BUILD_RECORD));
  execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['scripts/check-pdf-core-evidence.py',root,'-',out,'--self-test'],{stdio:'inherit'});
  const result=JSON.parse(readFileSync(join(out,'tamper.json')));
  assert.equal(result.rejected.length,14);
  for (const reason of ['failed required branches', 'invalidated results', 'unresolved checklist items', 'incomplete test run'])
    assert.ok(result.rejected.includes(reason));
  assert.equal(result.restored,true);
  assert.equal(sha(readFileSync(join(root,result.record))),result.source);
  const native=JSON.parse(readFileSync(join(root,result.record)));
  const input=sha(sample('pdf-87-native-replacement-font.pdf'));
  assert.equal(native.observations['arabic.json'].original,input);
});
