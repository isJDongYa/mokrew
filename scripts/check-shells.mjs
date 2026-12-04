import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { delimiter, join, resolve } from 'node:path';
import { tmpdir } from 'node:os';
import { spawn } from 'node-pty';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';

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
    const file = join(folder, shell + '-mokrew');
    const completion = execFileSync(process.execPath, ['dist/tree/cli.js', 'completion', shell], { encoding: 'utf8' });
    writeFileSync(file, completion);
    const bash = [
      'source "$1"', 'complete -p mokrew mk >/dev/null',
      'COMP_WORDS=(mk df msg co)', 'COMP_CWORD=3', '_mokrew_complete',
      'printf "%s\\n" "$@{COMPREPLY[@]}"',
      'COMP_WORDS=(mokrew ss new --wo)', 'COMP_CWORD=3', '_mokrew_complete',
      'printf "%s\\n" "$@{COMPREPLY[@]}"',
    ];
    const zsh = [
      'compdef() { :; }', 'compadd() { shift; print -rl -- "$@"; }', 'source "$1"',
      'words=(mk df msg co)', 'CURRENT=4', '_mokrew_complete',
      'words=(mokrew ss new --wo)', 'CURRENT=4', '_mokrew_complete',
    ];
    const text = execFileSync(shell, shell === 'zsh' ? ['-f', '-ec', zsh.join('\n'), 'shell', file]
      : ['--noprofile', '--norc', '-ec', bash.join('\n').replaceAll('$@{', '$' + '{'), 'shell', file],
    { env, encoding: 'utf8' });
    assert.deepEqual(text.trim().split(/\r?\n/), ['copy-last', '--workspace']);
  }
  console.log('Loaded zsh and bash completion scripts recognize aliases, subcommands and contextual options');

  const editor = join(folder, 'fixture-editor');
  writeFileSync(editor, '#!/bin/sh\nprintf "%s\\n" "edited by the configured editor" > "$1"\n', { mode: 0o700 });
  const command = await runInTerminal(['draft', 'msg', 'edit'], { ...env, EDITOR: editor });
  assert.equal(command.exitCode, 0, command.text);
  assert.equal((await host.runtime.dispatch('draft.show', { kind: 'message' })).body, 'edited by the configured editor\n');
  const failed = join(folder, 'cancel-editor');
  writeFileSync(failed, '#!/bin/sh\nexit 1\n', { mode: 0o700 });
  assert.equal((await runInTerminal(['draft', 'msg', 'edit'], { ...env, EDITOR: failed })).exitCode, 1);
  assert.equal((await host.runtime.dispatch('draft.show', { kind: 'message' })).body, 'edited by the configured editor\n');
  console.log('Draft edit opens the configured terminal editor and retains the draft on cancellation');
} finally {
  await host.close();
  rmSync(folder, { recursive: true, force: true });
}

function runInTerminal(args, env) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, ['dist/tree/cli.js', ...args], { cols: 80, rows: 24, name: 'xterm-256color', env });
    let text = '';
    const timer = setTimeout(() => { child.kill(); reject(new Error('Terminal editor did not exit')) }, 4000);
    child.onData(chunk => { text += chunk });
    child.onExit(exit => { clearTimeout(timer); resolve({ ...exit, text }) });
  });
}
