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
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { promisify } from 'node:util';
import { spawn as pty } from 'node-pty';
import { tuiScreen } from '../tui-screen.mjs';
import { installed, tree } from '../document-check.mjs';

const { measureTextWidth } = await installed('growth.tui.framework/dist/width.js');
const cliPath = join(tree, 'cli.js');

export async function checkTerminal(project, until, defaultId) {
  const { runtime, home, data, workspace, first } = project;
  const terminal = await runtime.dispatch('terminal.start', { session: first.id });
  await runtime.dispatch('terminal.write', { id: terminal.id,
    input: "i=0; while [ \"$i\" -lt 64 ]; do printf 'terminal fixture %s\\n' \"$i\"; i=$((i+1)); done; printf '%s\\n' 'pty-ok'; exit 7\r" });
  await until(async () => (await runtime.dispatch('terminal.read', { id: terminal.id })).exit?.code === 7, 'interactive terminal exit');
  assert.match((await runtime.dispatch('terminal.read', { id: terminal.id })).data, /pty-ok/);
  console.log('Interactive terminal streams output and exit status');

  let tui, screen;
  try {
    tui = pty(process.execPath, [cliPath, 'tui'], {
      cols: 105, rows: 28, name: 'xterm-256color',
      env: { ...process.env, MOKREW_DATA_DIR: data, MOKREW_SURFACE_DIR: join(home, 'surface'), MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '' },
    });
    screen = tuiScreen(tui, 105, 28);
    const frame = screen.text;
    const top = () => screen.lines()[0];
    await until(() => [workspace.name, 'Fixture Session', 'Fixture child', 'mokrew', 'Loose fixture']
      .every(name => frame().includes(name)), 'TUI grouped session tree');
    assert.ok(top().includes('会话树'));
    assert.ok(!top().includes(workspace.name));
    const clickTuiText = label => {
      const lines = screen.lines();
      const row = lines.findIndex(line => line.includes(label));
      assert.ok(row >= 0, label);
      const column = measureTextWidth(lines[row].slice(0, lines[row].indexOf(label))) + 1;
      tui.write(`\x1b[<0;${column};${row + 1}M`);
    };
    tui.write('\x1bOQ');
    await screen.wait(text => text.includes('✓ 会话树') && text.includes('设置'), 'TUI can open settings');
    tui.write('\x1b[B\x1b[B\r');
    await screen.wait(text => top().includes('设置') && text.includes('模型提供商'), 'TUI shows model settings');
    clickTuiText('模型提供商');
    await screen.wait(text => text.includes('上下文窗口上限 · 512K'), 'TUI shows the default context window');
    clickTuiText('上下文窗口上限');
    await screen.wait(text => text.includes('✓ 512K') && text.includes('模型默认'), 'TUI context choices are available');
    tui.write('\x1b[A\r');
    await screen.wait(text => text.includes('上下文窗口上限 · 256K'), 'TUI saves the selected context window');
    assert.equal(await runtime.dispatch('settings.get', { key: 'contextWindowLimit' }), '256K');
    await runtime.dispatch('settings.set', { values: { contextWindowLimit: '512K' } });
    await screen.wait(text => text.includes('上下文窗口上限 · 512K'), 'TUI receives the runtime setting update');
    tui.write('\x1b');
    await screen.wait(() => top().includes('会话树'), 'TUI returns to the tree after editing settings');
    screen.resize(82, 15);
    await screen.wait(text => /- 1\/\d+ \+/u.test(text) && text.includes('+/- 翻页'), 'TUI shows plus/minus pagination');
    assert.ok(!frame().includes('PgUp') && !frame().includes('PgDn'));
    tui.write('\x1b[61;2u');
    await screen.wait(text => text.includes('- 2/'), 'A plus reported with Shift advances a vertical page');
    tui.write('-');
    await screen.wait(text => text.includes('- 1/'), 'Minus goes back one page');
    tui.write('\x1b[6~');
    await screen.wait(text => text.includes('- 2/'), 'TUI PageDown advances a whole tree page');
    tui.write('\x1b[<64;22;9M');
    await screen.wait(text => text.includes('- 1/'), 'TUI wheel returns a whole tree page');
    const pagerRow = screen.lines().findIndex(line => /- 1\/\d+ \+/u.test(line));
    const pagerColumn = screen.lines()[pagerRow].indexOf('+') + 1;
    tui.write(`\x1b[<0;${pagerColumn};${pagerRow + 1}M`);
    await screen.wait(text => text.includes('- 2/'), 'Clicking the visible plus advances one page');
    tui.write('\x1b[5~');
    await screen.wait(text => text.includes('- 1/'), 'TUI PageUp returns a whole tree page');
    screen.resize(105, 28);
    tui.write('\x1bOQ');
    await until(() => frame().includes('✓ 会话树') && frame().includes('设置'), 'TUI page chooser');
    tui.write('\x1b[B\r');
    await until(() => top().includes('会话首页') && frame().includes('落墨生音…') && /┌─{8,}┐/u.test(frame()),
      'TUI opens the composer with a plain border on its own page');
    assert.ok(!frame().includes('输入消息'));
    tui.write('i中文🙂');
    await screen.wait(text => text.includes('中文🙂'), 'TUI writes into the focused field');
    tui.write('\x1b[1;2D改');
    await screen.wait(text => text.includes('中文改'), 'TUI replaces a selected grapheme');
    const clickedRow = screen.lines().findIndex(line => line.includes('中文改'));
    const clickedColumn = screen.lines()[clickedRow].indexOf('中文改') + 3;
    tui.write(`\x1b[<0;${clickedColumn};${clickedRow + 1}MX`);
    await screen.wait(text => text.includes('中X文改'), 'TUI places the cursor at the clicked column');
    tui.write('\x7f\x1b[F');
    tui.write('\n@src/prsr');
    await screen.wait(text => text.includes('parser.ts') && text.includes('工作区内'), 'TUI smart file reference in workspace');
    tui.write('\t');
    await screen.wait(text => text.includes('@parser.ts ×') && !text.includes('@src/prsr'), 'TUI accepts a file reference with Tab');
    tui.write('@@src/.../astm');
    await screen.wait(text => text.includes('引用目录') && text.includes('ast-models'), 'TUI skips intermediate folders');
    tui.write('\r');
    await screen.wait(text => text.includes('@parser.ts × @@ast-models ×'), 'TUI accepts the directory reference');
    tui.write('/wbrf');
    await screen.wait(text => text.includes('Web reference fixture'), 'TUI completes a fuzzy slash skill');
    tui.write('\t');
    await screen.wait(text => text.includes('@parser.ts × @@ast-models × /Web reference fixture ×'), 'TUI keeps all three typed references');
    tui.write('@guide.md');
    await screen.wait(text => text.includes('未找到匹配内容'), 'TUI scopes relative paths to the current workspace');
    tui.write('\x07');
    await screen.wait(text => text.includes('全局') && text.includes('› guide.md'), 'TUI switches path matching to global');
    tui.write('\r');
    await screen.wait(text => text.includes('@parser.ts × @@ast-models × /Web reference fixture × @guide.md ×'), 'TUI accepts the global match');
    tui.write('\x1b[15~');
    await screen.wait(text => text.includes('会话权限') && text.includes('✓ 只读'), 'TUI permissions open an anchored dropdown');
    tui.write('\x1b');
    await screen.wait(text => !text.includes('会话权限') && text.includes('中文改'), 'TUI closes the dropdown and retains the draft');
    tui.write('\x1b[A\x1b[F');
    screen.resize(34, 10);
    await screen.wait(text => text.includes('中文改') && text.includes('发送'), 'TUI narrow view preserves input and send');
    tui.write(':');
    await screen.wait(text => text.includes('中文改:'), 'TUI treats colon as text while editing');
    tui.write('\x1b');
    await screen.wait(text => text.includes('F6 焦点'), 'TUI leaves the field with Escape');
    tui.write(':q');
    await screen.wait(text => text.includes('quit') && text.includes(':q'), 'TUI opens a command field and completion list');
    assert.ok(!frame().includes('命令面板'));
    tui.write('\r');
    await screen.wait(text => text.includes('找不到这条命令') && text.includes('quit'), 'An incomplete command reports an error and keeps its suggestion');
    tui.write('\t');
    await screen.wait(text => text.includes(':quit') && !text.includes('找不到这条命令'), 'TUI command completion fills the field and clears the error');
    tui.write('\x1b');
    await screen.wait(text => !text.includes(':quit') && text.includes('中文改:'), 'TUI command close restores the prior page and draft');
    const tuiDraft = async () => (await runtime.dispatch('workbench.list')).find(item => item.kind === 'composer'
      && item.workspaceId === defaultId && !item.sessionId);
    await until(async () => (await tuiDraft())?.value.text === '中文改:\n', 'TUI persisted its draft with newline and caret position');
    assert.deepEqual((await tuiDraft()).value.references.map(item => item.kind), ['file', 'directory', 'skill', 'file']);
    const ended = new Promise(resolve => tui.onExit(resolve));
    tui.write(':quit\r');
    assert.equal((await Promise.race([ended, sleep(3000).then(() => { throw new Error('TUI did not exit') })])).exitCode, 0);
    tui = undefined;
    await runtime.dispatch('workbench.save', { kind: 'composer', slot: (await tuiDraft()).slot, workspace: defaultId, value: null });
    console.log('TUI verified single pages, keyboard and wheel navigation, editing, dropdowns, command completion, and typed references');
  } finally {
    screen?.dispose();
    tui?.kill();
  }
}

export async function checkDiagnosticRetry(project, rejectedModelInput, rejectedModelMessage, outdated) {
  const { runtime, workspace, data } = project;

  const cliChat = await runtime.dispatch('session.new', { name: 'CLI diagnostics', workspace: workspace.id });
  const cliEnv = { ...process.env, MOKREW_DATA_DIR: data, MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '', MOKREW_CLI_CONTEXT: 'diagnostics' };
  const execute = promisify(execFile);
  const cli = async (exit, ...args) => {
    const result = await execute(process.execPath, [cliPath, ...args, '--json'], { env: cliEnv, timeout: 15_000 })
      .catch(error => { assert.equal(error.code, exit, error.stderr); return error });
    assert.equal(result.code ?? 0, exit);
    return JSON.parse(result.stdout);
  };
  await cli(0, 'workspace', 'use', workspace.id);
  await cli(0, 'session', 'use', cliChat.id);
  await cli(0, 'message', rejectedModelInput);
  const cliFailure = await cli(1, 'message', 'send');
  assert.match(cliFailure.diagnostic.message, new RegExp(rejectedModelMessage));
  assert.doesNotMatch(JSON.stringify(await cli(0, 'session', 'content')), /has been removed/u);
  const alternate = outdated.models.find(item => item.id !== 'deepseek-flash');
  assert.ok(alternate, 'the fixture provider offers a second model');
  await cli(0, 'session', 'model', 'use', alternate.id);
  assert.equal((await cli(0, 'session', 'retry')).turnId, cliFailure.turnId);
  assert.equal((await runtime.dispatch('session.show', { id: cliChat.id })).turns[0].model.modelId, alternate.id);

  const tuiChat = await runtime.dispatch('session.new', { name: 'TUI diagnostics', workspace: workspace.id });
  const preferences = join(runtime.store.paths.tui, encodeURIComponent(runtime.snapshot().tree) + '.json');
  mkdirSync(runtime.store.paths.tui, { recursive: true });
  writeFileSync(preferences, JSON.stringify({ page: 'conversation', session: tuiChat.id, workspace: workspace.id, lang: 'zh-CN' }));
  let tui, screen;
  const launchTui = () => {
    screen?.dispose();
    tui = pty(process.execPath, [cliPath, 'tui'], { cols: 130, rows: 25, name: 'xterm-256color', env: cliEnv });
    screen = tuiScreen(tui, 130, 25);
  };
  const exitTui = async () => {
    const completed = new Promise(resolve => tui.onExit(resolve));
    tui.write(':quit\r');
    const result = await Promise.race([completed, sleep(3000).then(() => { throw new Error('Diagnostic TUI did not exit') })]);
    assert.equal(result.exitCode, 0);
    tui = undefined;
  };
  try {
    launchTui();
    await screen.wait(value => value.includes(tuiChat.name), 'TUI diagnostic chat is open');
    await runtime.dispatch('message.send', { session: tuiChat.id, text: rejectedModelInput });
    await screen.wait(value => value.includes(rejectedModelMessage), 'TUI shows the live provider diagnostic');
    await exitTui();
    launchTui();
    await screen.wait(value => /Resume generation|继续生成/u.test(value), 'TUI can retry after reopening');
    assert.doesNotMatch(screen.text(), /has been removed/u);
    await exitTui();
    console.log('CLI and TUI verified live diagnostics, clean transcripts and retry state');
  } finally {
    screen?.dispose();
    tui?.kill();
  }
}
