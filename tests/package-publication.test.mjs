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
import assert from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { movePackage, publishPackages } from '../scripts/package-publication.mjs';

test('only temporary Windows sharing failures are retried, with a finite deadline', async () => {
  for (const [platform, code, retries] of [
    ['win32', 'EPERM', 10], ['win32', 'EBUSY', 10], ['win32', 'EACCES', 10],
    ['win32', 'ENOENT', 0], ['win32', 'EEXIST', 0], ['linux', 'EPERM', 0], ['darwin', 'EBUSY', 0],
  ]) {
    const failure = Object.assign(new Error('sharing failure'), { code });
    const waits = [];
    const move = () => { throw failure };
    await assert.rejects(movePackage('source', 'destination', { platform, move, sleep: ms => waits.push(ms) }), failure);
    assert.equal(waits.length, retries);
    assert.ok(waits.reduce((total, ms) => total + ms, 0) <= 5500);
  }
  let calls = 0;
  await movePackage('from', 'to', {
    platform: 'win32', sleep: () => {},
    move: (from, to) => {
      assert.deepEqual([from, to], ['from', 'to']);
      if (++calls < 3) throw Object.assign(new Error('locked'), { code: 'EPERM' });
    },
  });
  assert.equal(calls, 3);
});

test('failed package replacement and launcher registration each restore the previous installation', async t => {
  const output = mkdtempSync(join(tmpdir(), 'Mokrew 打包 '));
  t.after(() => rmSync(output, { recursive: true, force: true, maxRetries: 5 }));
  const stage = join(output, 'stage');
  for (const [folder, value] of [[output, 'old'], [stage, 'new']]) {
    mkdirSync(join(folder, 'app'), { recursive: true });
    writeFileSync(join(folder, 'app', 'version'), value);
    writeFileSync(join(folder, 'start.cmd'), value);
  }
  const products = [join(stage, 'app'), join(stage, 'start.cmd')];
  await assert.rejects(publishPackages(stage, output, [...products, join(stage, 'missing')]), { code: 'ENOENT' });
  await assert.rejects(publishPackages(stage, output, products, () => { throw new Error('registration failed') }), /registration failed/);
  for (const [folder, value] of [[output, 'old'], [stage, 'new']]) {
    assert.equal(readFileSync(join(folder, 'app', 'version'), 'utf8'), value);
    assert.equal(readFileSync(join(folder, 'start.cmd'), 'utf8'), value);
    assert.ok(!existsSync(join(folder, 'previous-app')));
  }
});
