import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { delimiter, join, resolve } from 'node:path';
import { tmpdir } from 'node:os';
import { promisify } from 'node:util';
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
  for (const shell of ['zsh', 'bash']) {
    const call = script => run(shell, shell === 'zsh' ? ['-f', '-ec', script]
      : ['--noprofile', '--norc', '-ec', script], { env, timeout: 18_000 });
    const { stdout: listing } = await call('mk ws list --json');
    const [workspace] = JSON.parse(listing);
    assert.equal(workspace.number, 1);
    await call('mokrew workspace use 1 && mk ss new');
    await call('mk msg -- --help send ws');
    const { stdout } = await call('mokrew message --json');
    assert.equal(JSON.parse(stdout).body, '--help send ws');
    assert.match((await call('mk ss ct --help')).stdout, /mokrew session content/u);
    await call('mokrew message clear');
  }
  console.log('Verified canonical commands, aliases, and literal draft text in zsh and bash.');
} finally {
  await host.close();
  rmSync(folder, { recursive: true, force: true });
}
