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
import { test } from 'node:test';
import { installed } from '../document-check.mjs';

test('PDF-K-077 retired proof executable is neither registered nor inspected on upgrade', async () => {
  const { Environment } = await installed('growth.environment/dist/environment.js');
  const { programKinds } = await installed('contracts/dist/programs.js');
  assert.ok(!programKinds.includes('mutool'));
  const legacy = {
    revision: 2, registrations: [{ kind: 'mutool', path: '/legacy' }],
    defaults: { mutool: '/legacy' }, workspaces: { pdf: { mutool: '/legacy' } }
  };
  const store = { read: () => ({ environment: legacy }), write: () => assert.fail('unexpected write') };
  const checked = [];
  const env = new Environment(store, () => ({ id: 'pdf' }), {
    programHost: () => ({}),
    programCandidates: kind => { checked.push(kind); return []; },
    inspectProgram: () => assert.fail('unexpected executable probe')
  });
  try {
    const signal = new AbortController().signal;
    const report = await env.report('pdf', signal);
    assert.deepEqual(checked.sort(), [...programKinds].sort());
    assert.ok(report.groups.every(g => g.kind !== 'mutool' && g.preference === undefined));
    await assert.rejects(env.change('register', { kind: 'mutool', path: '/legacy' }, signal), /程序类型无效/u);
  } finally {
    env.close();
  }
});
