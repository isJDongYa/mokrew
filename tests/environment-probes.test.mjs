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
import test from 'node:test';
import { Environment } from '../dist/tree/node_modules/@mokrew/growth.environment/dist/environment.js';

function fixture(t, programs, inspect, preferences = {}) {
  const probes = [];
  const environment = { revision: 0, defaults: {}, workspaces: {}, registrations: [], ...preferences };
  const owner = new Environment({ read: () => ({ environment }) }, id => ({ id }), {
    programCandidates: kind => (programs[kind] ?? []).map(path => ({ path, source: 'path' })),
    async inspectProgram(kind, path, signal) {
      probes.push(path);
      return { path, ...await inspect(path, signal) };
    },
    shellLaunch: shell => ({ path: shell.path }),
    programHost: () => ({ name: 'fixture', platform: process.platform, arch: process.arch }),
  });
  t.after(() => owner.close());
  return { owner, probes, signal: new AbortController().signal };
}

test('concurrent tool catalogues share each probe and leave unused shells to the environment report', async t => {
  const { owner, probes, signal } = fixture(t, { shell: ['cmd', 'powershell'], node: ['node', 'other'] },
    path => path === 'cmd' || path === 'powershell' ? { shell: path } : { nodeCommand: true });
  const available = () => owner.shellPath(undefined, signal);
  assert.deepEqual(await Promise.all([available(), available()]), ['cmd', 'cmd']);
  assert.deepEqual(probes, ['cmd']);
  const open = () => owner.prepareShell(undefined, undefined, signal);
  const [first, second] = await Promise.all([open(), open()]);
  assert.equal(first.shell.path, 'cmd');
  assert.equal(second.node.path, 'node');
  assert.deepEqual(probes, ['cmd', 'node']);
  const { groups } = await owner.report(undefined, signal);
  assert.deepEqual(groups.find(group => group.kind === 'shell').programs.map(item => item.path), ['cmd', 'powershell']);
  assert.deepEqual(probes, ['cmd', 'node', 'other', 'powershell']);
  await open();
  assert.equal(probes.length, 4);
});

test('workspace then runtime preferences fall back in discovery order with role checks on shared results', async t => {
  const { owner, probes, signal } = fixture(t, { shell: ['cmd', 'global'], node: ['old', 'isolated'] },
    path => {
      if (path === 'missing') return { problem: 'missing' };
      if (path === 'cmd' || path === 'global') return { shell: 'cmd' };
      return { nodeCommand: true, isolated: path === 'isolated' };
    }, { workspaces: { workspace: { shell: 'missing' } }, defaults: { shell: 'global', node: 'old' },
      registrations: [{ kind: 'shell', path: 'global' }] });
  const prepared = await owner.prepareShell('workspace', undefined, signal);
  assert.equal(await owner.shellPath('workspace', signal), prepared.shell.path);
  assert.equal(prepared.shell.path, 'global');
  assert.equal(prepared.shell.registered, true);
  assert.equal(prepared.node.path, 'old');
  assert.equal((await owner.resolveProgram('extensionNode', signal)).path, 'isolated');
  assert.deepEqual(probes.filter(path => path !== 'old'), ['missing', 'global', 'isolated']);
  assert.equal(probes.filter(path => path === 'old').length, 1);
});

test('failed probes can retry, and refresh and expiry invalidate both discovery and inspection', async t => {
  t.mock.timers.enable({ apis: ['Date'] });
  const programs = { chrome: ['first'] };
  let failed = false;
  const { owner, probes, signal } = fixture(t, programs, () => {
    if (!failed) { failed = true; throw new Error('temporary probe error') }
    return { version: '144.0.0' };
  });
  const chrome = () => owner.resolveProgram('chrome', signal);
  await assert.rejects(chrome, /temporary probe error/);
  assert.equal((await chrome()).path, 'first');
  programs.chrome = ['second'];
  assert.equal((await chrome()).path, 'first');
  await owner.list({}, signal, true);
  assert.equal((await chrome()).path, 'second');
  programs.chrome = ['third'];
  t.mock.timers.tick(30_000);
  assert.equal((await chrome()).path, 'third');
  assert.deepEqual(probes, ['first', 'first', 'second', 'third']);
});

test('cancelling one catalogue does not cancel a shared probe or start fallback checks for it', async t => {
  const pending = Promise.withResolvers();
  const { owner, probes, signal } = fixture(t, { shell: ['cmd', 'powershell'] }, async (path, lifetime) => {
    await pending.promise;
    lifetime.throwIfAborted();
    return { shell: path };
  });
  const first = new AbortController();
  const stopped = owner.shellPath(undefined, first.signal);
  const current = owner.shellPath(undefined, signal);
  first.abort();
  pending.resolve();
  await assert.rejects(stopped, { name: 'AbortError' });
  assert.equal(await current, 'cmd');
  assert.deepEqual(probes, ['cmd']);
});
