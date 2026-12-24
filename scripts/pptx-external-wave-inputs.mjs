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
// Closed copies only. Lock the two editor generations independently.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { basename, join } from 'node:path';

export const samples = {
  P101: {volume:35, bytes:4844, duration:150, sha:'f12cd78380fd0cc272d47741bf25501f8be5c604df0fa4270d941db85abd4998'},
  P123: {volume:26, bytes:434568, duration:9051.875, sha:'d0e47865f66b901730cd29dc951bae9ff7782245459c9283c20b34628f91bc3f'},
};

export function waveInputs(fixtures, external, manifest, newer) {
  const records=JSON.parse(readFileSync(manifest));
  const result=[];
  for (const [key,expected] of Object.entries(samples)) {
    const info=records[key];
    const old=info.session ? join(external,'controls',key,info.session.file) : join(external,'991216'+key.slice(1)+'.pptx');
    result.push({key,expected,path:join(fixtures,info.name),side:'source',sha:info.source.sha256},
      {key,expected,path:old,side:'29182',sha:info.result.sha256});
    if (newer) {
      const data=JSON.parse(readFileSync(join(newer,key,'done.json')));
      assert.equal(data.input,info.source.sha256);
      assert.equal(basename(data.file),data.file);
      assert.match(data.file,/^\d+\.pptx$/);
      for(const step of ['close','save','verify']) {
        assert(data[step].quit);
        assert.equal(data[step].installedBefore.version,'12.1.30324');
        assert.deepEqual(data[step].installedBefore,data[step].installedAfter);
      }
      result.push({key,expected,path:join(newer,key,data.file),side:'30324',sha:data.output});
    }
  }
  return result;
}
