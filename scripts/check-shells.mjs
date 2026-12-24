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
import { execFile } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { delimiter, join, resolve } from 'node:path';
import { tmpdir } from 'node:os';
import { promisify } from 'node:util';
import { setTimeout as delay } from 'node:timers/promises';
import { spawn as spawnTerminal } from 'node-pty';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';

const run = promisify(execFile);
const folder = mkdtempSync(join(tmpdir(), 'mokrew-shell-check-'));
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(folder, 'default-workspace');
const host = await Host.open(join(folder, 'data'));
const invocation = [process.execPath, resolve('dist/tree/cli.js')].map(path => "'" + path.replaceAll("'", "'\\''") + "'").join(' ');
const env = {
  ...process.env, PATH: folder + delimiter + process.env.PATH, MOKREW_DATA_DIR: host.runtime.store.directory,
  MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '',
};
try {
  for (const name of ['mokrew', 'mk']) writeFileSync(join(folder, name), '#!/bin/sh\nexec ' + invocation + ' "$@"\n', { mode: 0o700 });
  writeFileSync(join(process.env.MOKREW_DEFAULT_WORKSPACE_DIR, 'ls'), 'file named like a CLI command');
  for (const shell of ['zsh', 'bash']) {
    const call = script => run(shell, shell === 'zsh' ? ['-f', '-ec', script]
      : ['--noprofile', '--norc', '-ec', script], { env: { ...env, MOKREW_CLI_CONTEXT: 'shell-check-' + shell }, timeout: 18_000 });
    const { stdout: listing } = await call('mk ws list --json');
    const [workspace] = JSON.parse(listing);
    assert.equal(workspace.number, 1);
    await call('mokrew workspace use 1 && mk ss new');
    await call('mk msg -- --help send ws');
    const { stdout } = await call('mokrew message --json');
    assert.equal(JSON.parse(stdout).body, '--help send ws');
    assert.match((await call('mk ss ct --help')).stdout, /mokrew session content/u);
    assert.match((await call('mk sp --help')).stdout, /mokrew sysprompt list\s+或\s+mk sp ls/u);
    assert.ok(JSON.parse((await call('mk sp ls --json')).stdout).some(item => item.current && item.isDefault));
    assert.match((await call('mk que ans --help')).stdout, /mokrew question answer/u);
    assert.match((await call('mk ss ct ls --help')).stdout, /mokrew session content list\s+或\s+mk ss ct ls/u);
    assert.match((await call('mk ss in ls --help')).stdout, /mokrew session input list/u);
    assert.deepEqual(JSON.parse((await call('mk prov ls --json')).stdout), []);
    await call('mk msg ans ls st');
    assert.equal(JSON.parse((await call('mk msg --json')).stdout).body, 'ans ls st');
    assert.equal(JSON.parse((await call('mk ref --json -- ls')).stdout).name, 'ls');
    assert.equal(JSON.parse((await call('mk ref ls --json')).stdout).length, 1);
    await call('mokrew message clear');
  }
  const workspace = host.runtime.snapshot().defaultWorkspaceId;
  const sessions = await Promise.all(['First terminal', 'Second terminal'].map(name =>
    host.runtime.dispatch('session.new', { name, workspace })));
  const endedAt = new Date(2024, 8, 5, 7, 8, 9).toISOString();
  host.runtime.store.write(state => {
    for (const { id } of sessions) {
      state.sessions.find(item => item.id === id).turns.push({
        id: 'turn-' + id, status: 'complete', stage: 'model', startedAt: endedAt, endedAt,
        supplements: [], cancelledSupplements: [], children: [],
        input: { requestId: 'request-' + id, source: { kind: 'user' }, at: endedAt, prompt: '', references: [], text: 'Shell test' },
        steps: [{ kind: 'assistant', tools: [], text: 'Shell response' }],
      });
    }
  });
  const terminals = sessions.map((session, index) => openShell(session.id, 'draft-' + index));
  try {
    await Promise.all(terminals.map(terminal => terminal.waitFor('draft-ready')));
    for (const terminal of terminals) terminal.advance();
    await Promise.all(terminals.map(terminal => terminal.waitFor('focus-ready')));
    for (const terminal of terminals) terminal.advance();
    for (const [index, terminal] of terminals.entries()) {
      const [draft, status] = await terminal.result();
      assert.equal(draft.body, 'draft-' + index);
      assert.equal(status.session.id, sessions[index].id);
      assert.equal(status.runtime.pid, host.address.pid);
    }
  } finally { for (const terminal of terminals) terminal.close() }
  console.log('Verified aliases in zsh and bash and independent drafts and sessions in two terminal shells.');
} finally {
  await host.close();
  rmSync(folder, { recursive: true, force: true });
}

function openShell(sessionId, body) {
  const script = [
    'mk ss new', 'mk msg ' + body, 'printf "draft-ready\\n"', 'read -r line',
    'mk message --json', 'mk session use ' + sessionId, 'printf "focus-ready\\n"', 'read -r line',
    'mk ss ct', 'mk ss ct | cat', 'mk ss ct --json', 'mk status --json',
  ].join('\n');
  const terminal = spawnTerminal('bash', ['--noprofile', '--norc', '-ec', script], {
    env: { ...env, MOKREW_CLI_CONTEXT: '' }, name: 'xterm-256color', cols: 120, rows: 24,
  });
  let output = '';
  let exit;
  terminal.onData(chunk => { output += chunk });
  terminal.onExit(result => { exit = result.exitCode });
  const timer = AbortSignal.timeout(20_000);
  const until = async (ready) => {
    while (!ready()) await delay(30, undefined, { signal: timer });
  };
  return {
    advance() { terminal.write('\r') },
    close() { if (exit === undefined) terminal.kill() },
    async waitFor(marker) {
      await until(() => output.includes(marker) || exit !== undefined);
      assert.ok(output.includes(marker), output);
    },
    async result() {
      await until(() => exit !== undefined);
      assert.equal(exit, 0, output);
      assert.equal(output.match(/Shell response\r?\n结束于 2024-09-05 07:08/gu)?.length, 1, output);
      assert.equal(output.match(/结束于/gu)?.length, 1, 'Piped and JSON output must not contain the display clock');
      return output.split(/\r?\n/u).filter(line => line.startsWith('{')).map(line => JSON.parse(line));
    },
  };
}
