import assert from 'node:assert/strict';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import './check-pdf-overprint.mjs';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fromTree = (pkg, file) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', file)));

test('PDF-K-077 retired proof executable is neither registered nor inspected on upgrade', async () => {
  const { Environment } = await fromTree('growth.environment', 'environment.js');
  const { programKinds } = await fromTree('contracts', 'programs.js');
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
