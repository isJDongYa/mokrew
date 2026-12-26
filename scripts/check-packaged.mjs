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
import { execFileSync, spawn } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { rm } from 'node:fs/promises';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { spawn as spawnTerminal } from 'node-pty';
import { terminalWidthFixture } from './terminal-width-fixture.mjs';
import { tuiScreen } from './tui-screen.mjs';
import { checkDockLayout } from './check-dock-layout.mjs';
import { verifyPlatformContents } from './package-runtime.mjs';
import { documentExtensions } from '@mokrew/contracts/file-format';

const bundle = resolve(process.argv[2]);
const mac = process.platform === 'darwin';
const windows = process.platform === 'win32';
const program = join(bundle, mac ? 'Contents/Resources/app' : 'resources/app');
verifyPlatformContents(program, { platform: process.platform, arch: process.arch });
execFileSync(process.execPath,['scripts/license-audit.mjs','verify','--installed',program],{stdio:'inherit'});
const executable = join(bundle, mac ? 'Contents/MacOS/mokrew' : windows ? 'mokrew.exe' : 'mokrew');
const commands = ['mokrew', 'mk'];
const bin = join(bundle, mac ? 'Contents/Resources/bin' : 'bin');
assert.deepEqual(readdirSync(bin).sort(), commands.map(name => name + (windows ? '.cmd' : '')).sort());
// Match the runtime's native resolution of Windows 8.3 temp directory aliases.
const temp = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew-package-test-')));
const coordination = createServer();
coordination.listen(0, '127.0.0.1');
await once(coordination, 'listening');
const lockPort = String(coordination.address().port);
await new Promise(resolve => coordination.close(resolve));
const env = { ...process.env, MOKREW_DATA_DIR: join(temp, 'state'), MOKREW_DEFAULT_WORKSPACE_DIR: join(temp, 'workspace'),
  MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '', MOKREW_TEST_RUNTIME_LOCK_PORT: lockPort };
delete env.ELECTRON_RUN_AS_NODE;
const cliEnv = { ...env, ELECTRON_RUN_AS_NODE: '1' };
const cli = join(program, 'cli.js');
const call = (...args) => execFileSync(executable, [cli, ...args], {
  env: cliEnv, encoding: 'utf8', windowsHide: true,
  // The initial version probe cold-starts the unpacked x64 Electron binary on Windows on Arm.
  timeout: windows && args[0] === 'version' ? 90_000 : 30_000,
});

function checkFileAssociations() {
  const { selection } = JSON.parse(readFileSync(join(program, 'tree-lock.json'),'utf8'));
  const formats = new Set(selection.formats);
  assert.equal(selection.browser, true);
  if (mac) {
    const info = join(bundle, 'Contents/Info.plist');
    const types = JSON.parse(execFileSync('/usr/bin/plutil', ['-extract', 'CFBundleDocumentTypes', 'json', '-o', '-', info]));
    assert.ok(types.every(type => type.LSHandlerRank === 'Alternate'));
    const declared = types.flatMap(type => type.LSItemContentTypes);
    assert.ok(declared.includes('public.plain-text'));
    for (const [format, type] of Object.entries({
      docx: 'org.openxmlformats.wordprocessingml.document', xlsx: 'org.openxmlformats.spreadsheetml.sheet',
      pptx: 'org.openxmlformats.presentationml.presentation', pdf: 'com.adobe.pdf',
    })) assert.equal(declared.includes(type), formats.has(format), type);
  } else if (windows && process.env.LOCALAPPDATA && bundle === join(process.env.LOCALAPPDATA, 'Programs/Mokrew/app')) {
    for (const extension of [...formats].flatMap(format => documentExtensions[format])) {
      const key = 'HKCU\\Software\\Classes\\' + extension + '\\OpenWithProgids';
      assert.match(execFileSync('reg.exe', ['query', key, '/v', 'Mokrew.Document'], { encoding: 'utf8' }), /Mokrew\.Document/u);
    }
  } else if (bundle === '/opt/mokrew') {
    const entry = readFileSync('/usr/share/applications/mokrew.desktop', 'utf8');
    assert.match(entry, /^Exec=\/opt\/mokrew\/mokrew -- %F$/mu);
    for (const [format, mime] of Object.entries({
      docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      pdf: 'application/pdf',
    })) assert.equal(entry.includes(mime + ';'), formats.has(format));
    assert.match(entry, /^MimeType=.*text\/plain;/mu);
  }
}

const checkTimeout = 25_000;
class DesktopProtocolError extends Error {}

async function waitFor(check, description) {
  const deadline = Date.now() + checkTimeout;
  let lastError;
  while (Date.now() < deadline) {
    try { const value = await check(); if (value) return value } catch (error) {
      if (error instanceof DesktopProtocolError) throw error;
      lastError = error;
    }
    await delay(100);
  }
  throw new Error(`未能验证 ${description}`, { cause: lastError });
}

async function checkTui(promote = false, expectedMode = 'tui') {
  let screen = '';
  let exit;
  const options = { name: 'xterm-256color', cols: 110, rows: 35, env };
  // On Windows a console parent must own the pseudo-terminal for the GUI
  // subsystem executable. Exercise the same command launcher users run.
  const terminal = windows
    ? spawnTerminal(join(env.SystemRoot, 'System32', 'cmd.exe'), ['/d', '/c', 'mokrew.cmd', 'tui'], { ...options, cwd: bin })
    : spawnTerminal(join(bin, 'mokrew'), ['tui'], options);
  const display = tuiScreen(terminal, 110, 35);
  terminal.onData(data => { screen += data });
  terminal.onExit(result => { exit = result });
  try {
    await display.wait(frame => /会话树|Sessions/u.test(frame) && frame.includes('F2'), 'mokrew tui 打开会话树');
    const start = JSON.parse(call('status', '--json')).runtime;
    assert.equal(start.mode, expectedMode);
    if (promote) {
      const persistent = JSON.parse(call('start', '--json'));
      assert.equal(persistent.mode, 'persistent');
      assert.equal(persistent.pid, start.pid);
      assert.equal(persistent.url, start.url);
    }
    terminal.write(':');
    // The palette can span several pages. Filter before checking the item,
    // then verify completion and invocation independently.
    await display.wait(frame => /可用命令|Available commands|Tab.+Esc/iu.test(frame), '冒号命令面板', checkTimeout);
    terminal.write('qui');
    await display.wait(frame => /退出 TUI|Quit TUI/u.test(frame), '冒号命令面板列出 quit', checkTimeout);
    terminal.write('\t');
    await display.wait(frame => /:\s*quit/u.test(frame), 'Tab 补全 quit', checkTimeout);
    terminal.write('\r');
    await waitFor(() => exit, 'TUI 退出');
    assert.equal(exit.exitCode, 0, screen.slice(-2400));
    if (!windows) assert.ok(screen.includes('\x1b[?1049l'), 'TUI 应恢复终端屏幕');
    if (promote || expectedMode !== 'tui') assert.equal(JSON.parse(call('status', '--json')).runtime.pid, start.pid);
    else assert.throws(() => call('status', '--json'), /运行端未启动/);
  } catch (error) {
    throw new Error('TUI ' + (exit ? 'exit ' + exit.exitCode : 'active') + '\n' + display.text().trim().slice(-1600), { cause: error });
  } finally {
    display.dispose();
    if (!exit) terminal.kill();
  }
}

async function checkWorkspaceThemes(evaluate, request) {
  const file = 'theme-probe.js';
  writeFileSync(join(env.MOKREW_DEFAULT_WORKSPACE_DIR, file), 'const themeProbe = 1;\n');
  const row = 'document.querySelector(\'.file-row[aria-label="' + file + '"]\')';
  await evaluate('document.querySelector("[data-rail-view=files]").click()');
  await waitFor(() => evaluate('Boolean(' + row + ')'), '工作区显示主题测试文件');
  await evaluate(row + '.click()');
  await waitFor(() => evaluate('Boolean(document.querySelector(".editorHost .monaco-editor-background"))'), '打开 Monaco 编辑器');
  await evaluate('document.querySelector("[data-rail-view=terminal]").click()');
  await evaluate('document.querySelector(\'.terminal-header button[aria-label="新建终端"]\').click()');
  await waitFor(() => evaluate('Boolean(document.querySelector(".terminal-tab[data-active=true]")'
    + ' && document.querySelector(".terminal-pane .xterm-viewport"))'), '打开运行中的终端');
  await evaluate('document.querySelector(".terminal-pane .xterm-helper-textarea").focus()');
  await request('Input.insertText', { text: 'echo mokrew-theme-output' });
  await request('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
  await request('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
  const terminalOutput = 'Array.from(document.querySelectorAll(".terminal-pane .xterm-rows > div"))'
    + '.some(row => row.textContent.trim() === "mokrew-theme-output")';
  await waitFor(() => evaluate(terminalOutput), '终端显示测试命令的输出');
  await evaluate(`(() => {
    const editor = monaco.editor.getEditors().find(item => item.getDomNode()?.closest('.editorHost'));
    editor.setValue('const themeProbe = 2;');
    editor.setPosition({ lineNumber: 1, column: 7 });
    window.themeFixture = {
      editor, terminal: document.querySelector('.terminal-pane .xterm'),
      terminalId: document.querySelector('.terminal-tab[data-active=true]').dataset.terminalId,
    };
  })()`);
  const readPaint = () => evaluate(`(() => {
    const body = getComputedStyle(document.body);
    const style = selector => getComputedStyle(document.querySelector(selector));
    return {
      theme: document.documentElement.dataset.theme,
      background: body.backgroundColor,
      foreground: body.color,
      editor: style('.editorHost .monaco-editor-background').backgroundColor,
      terminal: style('.terminal-pane').backgroundColor,
      viewport: style('.terminal-pane .xterm-viewport').backgroundColor,
      terminalText: style('.terminal-pane .xterm-rows').color,
    };
  })()`);
  const matchingPaint = paint => paint.editor === paint.background && paint.terminal === paint.background
    && paint.viewport === paint.background && paint.terminalText === paint.foreground;
  const initial = await readPaint();
  assert.ok(matchingPaint(initial), JSON.stringify(initial));
  for (const [theme, label] of [['light', '浅色'], ['dark', '深色']]) {
    await evaluate('document.querySelector("[data-rail-view=account]").click()');
    await evaluate('document.querySelector("[data-management-focus=module-settings]").click()');
    await evaluate('document.querySelector("[data-management-focus=general]").click()');
    await evaluate('document.querySelector(' + JSON.stringify('.theme-options button[aria-label="' + label + '"]') + ').click()');
    await evaluate('document.querySelector("[data-management-focus=preferences-save]").click()');
    await waitFor(async () => {
      const paint = await readPaint();
      assert.equal(paint.theme, theme);
      assert.ok(matchingPaint(paint), JSON.stringify(paint));
      return true;
    }, '编辑器和终端切换到' + label + '配色');
    await evaluate('document.querySelector(\'.management-header button[aria-label="关闭管理中心"]\').click()');
    assert.equal((await readPaint()).background === initial.background, theme === 'dark');
    assert.equal(await evaluate(`(() => {
      const { editor, terminal, terminalId } = window.themeFixture;
      return editor.getDomNode().isConnected && editor.getValue() === 'const themeProbe = 2;'
        && editor.getPosition().column === 7 && terminal === document.querySelector('.terminal-pane .xterm')
        && terminalId === document.querySelector('.terminal-tab[data-active=true]').dataset.terminalId;
    })()`), true, '编辑器保留草稿和光标，终端保留原会话');
    assert.equal(await evaluate(terminalOutput), true, '主题切换保留终端输出');
  }
}

async function checkWorkspaceTypography(evaluate, request) {
  const run = fn => evaluate('(' + fn.toString() + ')()');
  const enter = async () => {
    await request('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
    await request('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
  };
  const focusTerminal = () => run(() => document.querySelector('.terminal-pane .xterm-helper-textarea').focus());
  const readTerminal = () => run(async () => {
    const { token } = await window.mokrew.connection();
    const response = await fetch('/api/action', {
      method: 'POST',
      headers: { authorization: 'Bearer ' + token, 'content-type': 'application/json', 'x-mokrew-entry': 'desktop' },
      body: JSON.stringify({ action: 'terminal.read', args: { id: window.themeFixture.terminalId } }),
    });
    const { result } = await response.json();
    return { status: result?.status, tail: result?.data?.slice(-4096) };
  });
  const measureColumns = async ({ rows, done }, description) => {
    const measured = await waitFor(async () => {
      const { columns, samples } = await evaluate(`(() => {
        const rows = [...document.querySelectorAll('.terminal-pane .xterm-rows > div')];
        const columns = ${JSON.stringify(rows)}.map(text => {
          const row = rows.find(row => row.textContent.trim() === text);
          if (!row) return null;
          const nodes = document.createTreeWalker(row, NodeFilter.SHOW_TEXT);
          for (let node = nodes.nextNode(); node; node = nodes.nextNode()) {
            const marker = node.data.indexOf('|');
            if (marker < 0) continue;
            const range = new Range();
            range.setStart(node, marker);
            range.setEnd(node, marker + 1);
            return range.getBoundingClientRect().left - row.getBoundingClientRect().left;
          }
          return null;
        });
        const samples = rows.map(row => row.textContent.trim()).filter(Boolean).slice(0, 6);
        return { columns, samples };
      })()`);
      assert.ok(columns.every(Number.isFinite), JSON.stringify({ columns, samples }));
      assert.ok(Math.abs(columns[0] - columns[1]) < 1, JSON.stringify(columns));
      return columns;
    }, description);
    await enter();
    // A long shell prompt can scroll the completion line out of a small
    // viewport. Check the transcript after checking both live rows above.
    await waitFor(async () => {
      const view = await readTerminal();
      return view.status === 'idle' && view.tail.includes(done);
    }, '终端完成列宽测量并返回提示符');
    return measured;
  };
  const cwd = env.MOKREW_DEFAULT_WORKSPACE_DIR;
  const initial = terminalWidthFixture(cwd, 'A中文B', 'ABCDEF');
  await focusTerminal();
  await request('Input.insertText', { text: 'node ' + initial.file });
  await enter();
  const originalColumns = await measureColumns(initial, '默认字号下中英占用相同列宽');
  // Keep the command typed before resizing in the foreground until we have
  // measured its output at the new size. The file records every execution.
  const resized = terminalWidthFixture(cwd, 'C中文D', 'GHIJKL');
  const proof = join(cwd, 'input-proof.txt');
  writeFileSync(join(cwd, 'edit.cjs'),
    "require('node:fs').appendFileSync('input-proof.txt','1'); require('./" + resized.file + "');\n");
  await focusTerminal();
  await request('Input.insertText', { text: 'node edit.cjs' });
  await waitFor(async () => (await readTerminal()).status === 'busy'
    && await run(() => document.querySelector('.terminal-pane .xterm-rows').textContent.includes('edit.cjs')), '终端已收到待提交命令');
  await run(() => {
    const { editor, terminal, terminalId } = window.themeFixture;
    editor.setValue(Array.from({ length: 90 }, (_, line) => '// Line ' + (line + 1)).join('\n'));
    editor.pushUndoStop();
    editor.executeEdits('typography-test', [{ range: new monaco.Range(48, 1, 48, 1), text: '// Unsaved ' }]);
    editor.pushUndoStop();
    editor.setSelection(new monaco.Range(48, 4, 48, 11));
    editor.setScrollTop(editor.getTopForLineNumber(43), monaco.editor.ScrollType.Immediate);
    window.typographyFixture = { editor, terminal, terminalId, model: editor.getModel(), value: editor.getValue(),
      selection: editor.getSelection(), top: editor.getVisibleRanges()[0].startLineNumber };
  });
  await run(() => document.querySelector('[data-rail-view=account]').click());
  await run(() => document.querySelector('[data-management-focus=module-settings]').click());
  await run(() => document.querySelector('[data-management-focus=general]').click());
  const sizes = () => run(() => {
    const style = selector => getComputedStyle(document.querySelector(selector));
    return [style('body').fontSize, style('.typography-preview-reading').fontSize,
      window.typographyFixture.editor.getRawOptions().fontSize + 'px', style('.terminal-pane .xterm-rows').fontSize];
  });
  const expected = ['13px', '13px', '14px', '13px'];
  assert.deepEqual(await sizes(), expected);
  const changes = [['uiSize', 2], ['conversationSize', 3], ['editorSize', 4], ['terminalSize', 5]];
  for (const [index, [key, increase]] of changes.entries()) {
    const selector = '.settings-stepper[data-font-size=' + key + '] button:last-child';
    for (let count = 0; count < increase; count++) await evaluate('document.querySelector(' + JSON.stringify(selector) + ').click()');
    expected[index] = (parseInt(expected[index], 10) + increase) + 'px';
    await waitFor(async () => { assert.deepEqual(await sizes(), expected); return true }, key + ' 独立即时生效');
  }
  assert.equal(await run(() => {
    const { editor, model, terminal, terminalId, selection, value, top } = window.typographyFixture;
    return model === editor.getModel() && model.canUndo() && editor.getDomNode().isConnected && editor.getValue() === value
      && selection.equalsSelection(editor.getSelection()) && Math.abs(editor.getVisibleRanges()[0].startLineNumber - top) <= 1
      && terminal === document.querySelector('.terminal-pane .xterm')
      && terminalId === document.querySelector('.terminal-tab[data-active=true]').dataset.terminalId;
  }), true, '编辑器保留草稿、选区和滚动，终端保留原实例');
  await run(() => document.querySelector('.management-header button[aria-label="关闭管理中心"]').click());
  await run(() => {
    const { editor } = window.typographyFixture;
    editor.focus();
    editor.trigger('typography-test', 'undo', null);
  });
  await waitFor(() => run(() => !window.typographyFixture.editor.getValue().includes('// Unsaved // Line 48')), '修改字号后仍可撤销编辑');
  await run(() => window.typographyFixture.editor.trigger('typography-test', 'redo', null));
  await waitFor(() => run(() => window.typographyFixture.editor.getValue().includes('// Unsaved // Line 48')), '修改字号后仍可重做编辑');
  assert.equal(existsSync(proof), false, '调整字号不提交终端输入');
  await focusTerminal();
  await enter();
  await waitFor(() => existsSync(proof), '回车执行字号调整前的输入');
  const resizedColumns = await measureColumns(resized, '字号调整前输入的命令执行后中英混排继续对齐');
  assert.equal(readFileSync(proof, 'utf8'), '1', '待提交命令只执行一次');
  assert.ok(resizedColumns[0] > originalColumns[0], '新字号扩大了终端的字符格');
}

async function dragFile(evaluate, request, selector, file) {
  const point = await evaluate('(() => { const rect = document.querySelector(' + JSON.stringify(selector)
    + ').getBoundingClientRect(); return { x: Math.round(rect.x + rect.width / 2), y: Math.round(rect.y + rect.height / 2) }; })()');
  const drag = { ...point, data: { items: [], files: [file], dragOperationsMask: 1 } };
  for (const type of ['dragEnter', 'dragOver', 'drop']) await request('Input.dispatchDragEvent', { type, ...drag });
}

async function checkOnboarding(evaluate, dismiss, expectedLimit, nextLimit) {
  const step = id => waitFor(() => evaluate(`document.querySelector('.onboarding')?.dataset.step === '${id}'`), '启动导览 ' + id);
  const click = selector => evaluate(`document.querySelector('${selector}').click()`);
  await step('language');
  assert.equal(await evaluate('document.querySelector("#workbench").hidden'), true);
  assert.equal(await evaluate(`(() => {
    const root = document.querySelector('.onboarding').getBoundingClientRect();
    const close = document.querySelector('.setup-close');
    const box = close.getBoundingClientRect();
    return outerWidth === innerWidth && outerHeight === innerHeight &&
      root.x === 0 && root.y === 0 && root.width === innerWidth && root.height === innerHeight &&
      box.top >= 0 && box.top < 20 && box.right <= innerWidth && box.right > innerWidth - 20 &&
      close.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2)) &&
      getComputedStyle(close).webkitAppRegion === 'no-drag';
  })()`), true, '导览无原生边框、填满独立窗口且右上角可关闭');
  if (dismiss) {
    await evaluate('setTimeout(() => document.querySelector(".setup-close").click(), 50); true');
    return;
  }
  await click('[data-value="en-US"]');
  assert.equal(await evaluate('document.querySelector(".setup-close").ariaLabel'), 'Close');
  assert.equal(await evaluate('document.documentElement.lang'), 'en-US');
  await click('.setup-skip');
  await step('account');
  assert.equal(await evaluate('document.documentElement.lang'), 'zh-CN');
  await click('.setup-skip');
  await step('theme');
  await click('[data-value="light"]');
  assert.equal(await evaluate('document.documentElement.dataset.theme'), 'light');
  await click('.setup-skip');
  await step('model');
  assert.equal(await evaluate('document.documentElement.dataset.theme'), 'dark');
  await waitFor(() => evaluate("!!document.querySelector('.onboarding option[value=\"preset:deepseek\"]')"), '导览读取模型提供商');
  const budget = 'select[name=contextWindowLimit]';
  const currentLimit = () => evaluate("document.querySelector('" + budget + "')?.value");
  const change = (name, value) => evaluate("(() => { const field = document.querySelector('select[name=" + name + "]');"
    + " field.value = " + JSON.stringify(value) + "; field.dispatchEvent(new Event('change', { bubbles: true })); return field.value })()");
  assert.deepEqual(await evaluate("Array.from(document.querySelector('" + budget + "').options, o => o.text)"),
    ['256K', '512K', '768K', '1M', '模型默认']);
  assert.equal(await currentLimit(), expectedLimit);
  assert.equal(await change('contextWindowLimit', '768K'), '768K');
  await change('provider', 'preset:deepseek');
  assert.equal(await currentLimit(), '768K', '切换提供商保留本页预算');
  await click('.setup-skip');
  await step('workspace');
  await click('.setup-back');
  await step('model');
  await waitFor(async () => await currentLimit() === expectedLimit, '跳过模型设置不改预算');
  assert.equal(await change('contextWindowLimit', nextLimit), nextLimit);
  await click('.setup-next');
  await step('workspace');
  await click('.setup-back');
  await step('model');
  await waitFor(async () => await currentLimit() === nextLimit, '未配置提供商也能单独保存预算');
  await click('.setup-skip');
  await step('workspace');
  assert.equal(await evaluate('document.querySelector("#setup-title").textContent'), '选择默认工作区');
  assert.equal(await evaluate('document.querySelector(".setup-folder p").textContent'), realpathSync.native(env.MOKREW_DEFAULT_WORKSPACE_DIR));
  await evaluate('setTimeout(() => document.querySelector(".setup-skip").click(), 50); true');
}

async function checkDesktop(expectedMode = 'persistent', dockCheck, { mode = 'auto', show = false, dismiss = false } = {}) {
  const site = createServer((_request, response) => {
    response.writeHead(200, { 'content-type': 'text/html' });
    response.end('<title>Native browser fixture</title><p>Rendered by the packaged Electron browser.</p>');
  });
  site.listen(0, '127.0.0.1');
  await once(site, 'listening');
  const fixture = 'http://127.0.0.1:' + site.address().port;
  const profile = join(temp, 'profile-' + expectedMode);
  const coldFile = join(temp, '冷启动 file.txt');
  const secondFile = join(temp, '第二份 file.txt');
  const draftText = 'Unsaved draft preserved by the desktop file opener.';
  const external = expectedMode === 'desktop' ? ['--', coldFile, secondFile] : [];
  if (external.length) {
    writeFileSync(coldFile, 'Original outside the workspace.');
    writeFileSync(secondFile, 'Second file outside the workspace.');
  }
  const marker = join(profile, 'DevToolsActivePort');
  rmSync(marker, { force: true });
  const child = spawn(executable, ['--headless', '--disable-gpu', '--remote-debugging-port=0', '--user-data-dir=' + profile, ...external],
    { env: { ...env, MOKREW_ONBOARDING: mode }, stdio: ['ignore', 'ignore', 'pipe'] });
  const closed = once(child, 'close');
  let stderr = '';
  child.stderr.on('data', data => { stderr = (stderr + data).slice(-3000) });
  let socket;
  try {
    const port = await waitFor(() => existsSync(marker) && readFileSync(marker, 'utf8').split(/\r?\n/u)[0], '打包应用启动');
    async function connectPage(previous) {
      const page = await waitFor(async () => {
        const result = await fetch(`http://127.0.0.1:${port}/json/list`, { signal: AbortSignal.timeout(1000) });
        const pages = (await result.json()).filter(item => item.type === 'page');
        if (pages.some(item => item.id === previous)) return;
        return pages.find(item => /^http:\/\/127\.0\.0\.1:/u.test(item.url));
      }, previous ? '关闭导览并启动独立工作台' : '桌面运行端连接');
      socket = new WebSocket(page.webSocketDebuggerUrl);
      await once(socket, 'open', { signal: AbortSignal.timeout(8000) });
      return page.id;
    }
    const firstPage = await connectPage();
    let nextId = 0;
    function request(method, params) {
      const id = ++nextId;
      const target = socket;
      const operation = method + ' ' + (params.expression ?? params.type ?? '').replace(/\s+/gu, ' ').trim().slice(0, 140);
      const started = performance.now();
      return new Promise((resolve, reject) => {
        // Runtime.evaluate awaits real work, including IPC, layout and fetch.
        // Give it the same bound as the operation and never replay a lost command.
        const timeout = setTimeout(() => fail('桌面渲染超时'), checkTimeout);
        function cleanup() {
          clearTimeout(timeout);
          target.removeEventListener('message', respond);
          target.removeEventListener('close', disconnected);
          target.removeEventListener('error', disconnected);
        }
        function fail(reason) {
          cleanup();
          reject(new DesktopProtocolError(reason + ' ' + operation));
        }
        function disconnected() { fail('桌面调试连接已断开') }
        function respond(event) {
          const reply = JSON.parse(event.data);
          if (reply.id !== id) return;
          if (reply.error) return fail(reply.error.message);
          cleanup();
          const elapsed = Math.round(performance.now() - started);
          if (elapsed >= 3000) console.log('桌面操作耗时 ' + elapsed + ' ms ' + operation);
          const exception = reply.result.exceptionDetails;
          if (exception) reject(new Error(operation + '\n' + (exception.exception?.description ?? exception.text)));
          else resolve(reply.result);
        }
        if (target.readyState !== WebSocket.OPEN) return disconnected();
        target.addEventListener('message', respond);
        target.addEventListener('close', disconnected);
        target.addEventListener('error', disconnected);
        target.send(JSON.stringify({ id, method, params }));
      });
    }
    const evaluate = async expression => (await request('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true })).result?.value;
    if (show) {
      await checkOnboarding(evaluate, dismiss, mode === '1' ? '256K' : '512K', mode === '1' ? 'model-default' : '256K');
      if (dismiss) {
        await waitFor(() => child.exitCode !== null, '右上角关闭导览退出桌面');
        assert.equal(child.exitCode, 0);
        assert.equal(readFileSync(join(profile, 'onboarding'), 'utf8').trim(), 'pending');
        return;
      }
      await connectPage(firstPage);
      await waitFor(() => evaluate('!document.querySelector(".onboarding") && !document.querySelector("#workbench").hidden'), '跳过所有设置进入工作台');
      assert.equal(readFileSync(join(profile, 'onboarding'), 'utf8').trim(), 'complete');
    }
    async function closeWorkbench() {
      await evaluate('setTimeout(() => window.close(), 50); true');
      await waitFor(() => child.exitCode !== null, '关闭主窗口退出桌面');
      assert.equal(child.exitCode, 0);
    }
    if (dockCheck) {
      const geometry = await checkDockLayout(evaluate, waitFor, request, dockCheck.side, dockCheck.previous);
      await closeWorkbench();
      return geometry;
    }
    await waitFor(() => evaluate('Boolean(document.querySelector(".composer .configure-model"))'), '桌面工作台加载');
    const runtime = JSON.parse(call('status', '--json')).runtime;
    assert.equal(runtime.mode, expectedMode);
    if (expectedMode === 'desktop') {
      const favicon = await evaluate('document.querySelector(\'link[rel="icon"]\')?.href');
      assert.equal(favicon, new URL('/mokrew.svg', runtime.url).href);
      const icon = await fetch(favicon);
      assert.equal(icon.status, 200);
      assert.equal(icon.headers.get('content-type'), 'image/svg+xml');
      assert.equal(await icon.text(), readFileSync(join(program, 'node_modules/@mokrew/growth.web/assets/mokrew.svg'), 'utf8'));
      // Workers, language packs and math fonts are fetched lazily, after the shell opens.
      for (const path of [
        'monaco/vs/loader.js', 'monaco/vs/base/worker/workerMain.js', 'monaco/vs/language/json/jsonWorker.js',
        'icons/search.svg', 'katex/katex.min.js', 'katex/fonts/KaTeX_Main-Regular.woff2',
        'purify.js', 'xterm.js', 'xterm.css', 'fit.js',
      ]) {
        const response = await fetch(new URL('/vendor/' + path, runtime.url));
        assert.equal(response.status, 200, path);
        assert.ok((await response.arrayBuffer()).byteLength, path);
      }
      const tabs = () => evaluate(`[...document.querySelectorAll('[data-file-tab=true]')].map(tab => ({
        name: tab.querySelector('.tab-name')?.textContent, active: tab.dataset.active === 'true',
      }))`);
      await waitFor(async () => {
        const files = await tabs();
        return files.some(tab => tab.name === '冷启动 file.txt') && files.some(tab => tab.name === '第二份 file.txt' && tab.active);
      }, '冷启动依次打开两个外部文件');
      const reopen = file => execFileSync(executable, ['--headless', '--user-data-dir=' + profile, '--', file],
        { env, stdio: 'ignore', timeout: 10_000, windowsHide: true });
      reopen(coldFile);
      await waitFor(() => evaluate('globalThis.monaco?.editor.getEditors().some(editor => editor.getValue() === "Original outside the workspace.")'),
        '把文件交给已运行的桌面');
      const edit = 'monaco.editor.getEditors().find(item => item.getDomNode()?.closest(".editorHost"))';
      await evaluate(edit + '.setValue(' + JSON.stringify(draftText) + ')');
      reopen(secondFile);
      await waitFor(async () => (await tabs()).some(tab => tab.name === '第二份 file.txt' && tab.active), '再次打开第二个文件');
      reopen(coldFile);
      await waitFor(() => evaluate(edit + '?.getValue() === ' + JSON.stringify(draftText)), '重复打开保留未保存的草稿');
      assert.equal((await tabs()).filter(tab => tab.name === '冷启动 file.txt').length, 1);
      assert.equal(readFileSync(coldFile, 'utf8'), 'Original outside the workspace.');
      const dragged = join(temp, '拖入 file.txt');
      writeFileSync(dragged, 'Backed by an on-disk file.');
      await dragFile(evaluate, request, '.editorHost', dragged);
      await waitFor(async () => (await tabs()).some(tab => tab.name === '拖入 file.txt' && tab.active), '拖入工作台后打开本地原件');
      assert.equal(await evaluate('document.querySelectorAll(".composer-attachment").length'), 0);
      console.log('已验证桌面冷启动多文件、运行中转交、草稿复用和外部文件拖放。');
      await checkTui(false, 'desktop');
      await evaluate('document.querySelector("[data-rail-view=account]").click()');
      await evaluate('document.querySelector("[data-management-focus=module-runtime]").click()');
      assert.equal(await evaluate('document.querySelector(".management-runtime a").href'), new URL(runtime.url).href);
      const events = new AbortController();
      const web = await fetch(new URL('/api/events', runtime.url), { signal: events.signal,
        headers: { 'x-mokrew-entry': 'web', 'x-mokrew-web-origin': new URL(runtime.url).origin } });
      assert.equal(web.status, 200);
      try {
        await evaluate('setTimeout(() => window.close(), 50); true');
        await waitFor(() => child.exitCode !== null, '关闭主窗口退出桌面');
        assert.equal(child.exitCode, 0);
        assert.throws(() => call('status', '--json'), /运行端未启动/);
        await assert.rejects(fetch(runtime.url), undefined, '桌面退出时停止它启动的服务，即使 Web 仍然在线');
      } finally { events.abort() }
      return;
    }
    assert.deepEqual(await evaluate(`(async () => {
      const { token, browserHostToken } = await window.mokrew.connection();
      const headers = { authorization: 'Bearer ' + token, 'content-type': 'application/json', 'x-mokrew-entry': 'desktop' };
      const visible = async extra => {
        const response = await fetch('/api/action', { method: 'POST', headers: { ...headers, ...extra },
          body: JSON.stringify({ action: 'tool.catalog', args: { clientEntry: 'desktop' } }) });
        return (await response.json()).result.some(tool => tool.name === 'internal_browser_open');
      };
      return [await visible({}), await visible({ 'x-mokrew-desktop-host': browserHostToken })];
    })()`), [false, true], '只有通过原生宿主身份校验的桌面入口有内置工具');
    const localFile = join(temp, 'local-reference.txt');
    writeFileSync(localFile, 'Local application file reference.');
    await dragFile(evaluate, request, '.composer textarea', localFile);
    await waitFor(async () => {
      const path = await evaluate(`Array.from(document.querySelectorAll('.composer-attachment[data-reference-kind=file]'))
        .find(chip => chip.querySelector('.attachment-name')?.textContent === 'local-reference.txt')?.dataset.hint`);
      return path && realpathSync.native(path) === realpathSync.native(localFile);
    }, '拖入会话输入框时仍保留本地路径引用');
    await evaluate('document.querySelector("[data-rail-view=browser]").click()');
    await waitFor(() => evaluate('Boolean(document.querySelector(".browser-address input"))'), '桌面打开原生浏览器 Dock');
    const activeTab = '.browser-tab[data-active=true]';
    const closeTab = async (selector, description, { background = false } = {}) => {
      await request('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 0, y: 0 });
      // A late resize can reveal the active tab again on a narrow strip. Only
      // scroll to background tabs. New active tabs must be visible on their own.
      const locate = () => evaluate(`(() => {
        const tab = document.querySelector(${JSON.stringify(selector)});
        const close = tab?.querySelector('.tab-close:enabled');
        if (!close || tab.matches(':hover') || Number(getComputedStyle(close).opacity) === 0) return null;
        if (${background} && tab.dataset.active !== 'false') return null;
        const bounds = close.getBoundingClientRect();
        const x = bounds.x + bounds.width / 2, y = bounds.y + bounds.height / 2;
        if (close.contains(document.elementFromPoint(x, y))) return { x, y };
        if (${background}) tab.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'instant' });
        return null;
      })()`);
      let previous;
      const { x, y } = await waitFor(async () => {
        const point = await locate();
        const stable = point && point.x === previous?.x && point.y === previous?.y;
        previous = point;
        return stable && point;
      }, description);
      await request('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button: 'left', clickCount: 1 });
      await request('Input.dispatchMouseEvent', { type: 'mouseReleased', x, y, button: 'left', clickCount: 1 });
    };
    const emptyTabs = () => waitFor(() => evaluate('Boolean(document.querySelector(".browser-home:not([hidden])"))'
      + ' && !document.querySelector(".browser-tab")'), '关闭最后一个标签后回到浏览器起始页');
    const openTab = async expectedCount => {
      // The page list can update via the event stream before the add handler
      // finishes refreshing. A disabled button silently ignores the next click.
      const before = await waitFor(() => evaluate('document.querySelector(".browser-new-tab:enabled")'
        + ' && Array.from(document.querySelectorAll(".browser-tab"), tab => tab.dataset.pageId)'), '新标签页按钮可用');
      assert.equal(before.length, expectedCount - 1);
      await evaluate('document.querySelector(".browser-new-tab:enabled").click()');
      await waitFor(() => evaluate('document.querySelectorAll(".browser-tab").length === ' + expectedCount
        + ' && document.querySelector(".browser-tab[data-active=true][data-page-id] .browser-tab-name")?.textContent === "新标签页"'
        + ' && !' + JSON.stringify(before) + '.includes(document.querySelector(".browser-tab[data-active=true]").dataset.pageId)'
        + ' && Boolean(document.querySelector(".browser-new-tab:enabled"))'
        + ' && Boolean(document.querySelector(".browser-home:not([hidden])"))'), '加号打开并选中新标签页 ' + expectedCount);
    };
    await closeTab(activeTab, '首次打开的空白标签有可见的关闭按钮');
    await emptyTabs();
    await openTab(1);
    const backgroundTab = await evaluate('document.querySelector(".browser-tab[data-active=true]").dataset.pageId');
    await openTab(2);
    const foregroundTab = await evaluate('document.querySelector(".browser-tab[data-active=true]").dataset.pageId');
    const backgroundSelector = '.browser-tab[data-page-id="' + backgroundTab + '"]';
    await closeTab(backgroundSelector, '未选中的标签无需悬停即可关闭', { background: true });
    await waitFor(() => evaluate('document.querySelectorAll(".browser-tab").length === 1'
      + ' && document.querySelector(".browser-tab[data-active=true]")?.dataset.pageId === ' + JSON.stringify(foregroundTab)),
      '关闭未选中的标签保留当前标签');
    await closeTab(activeTab, '最后一个原生标签有可见的关闭按钮');
    await emptyTabs();
    await openTab(1);
    await evaluate('(() => { const box = document.querySelector(".browser-address input"); box.value = '
      + JSON.stringify(fixture) + '; box.form.requestSubmit(); })()');
    await waitFor(() => evaluate('document.querySelector(".browser-tab[data-active=true] .browser-tab-name")?.textContent.includes("Native browser fixture")'
      + ' && !document.querySelector(".browser-native")?.hidden && !document.querySelector(".browser-preview")'), '原生页面由 Electron 加载');
    const originalTab = await evaluate('document.querySelector(".browser-tab[data-active=true]").dataset.pageId');
    for (let count = 2; count <= 9; count += 1) await openTab(count);
    assert.ok(await evaluate('document.querySelector(".browser-tabs").scrollWidth > document.querySelector(".browser-tabs").clientWidth'));
    await closeTab(activeTab, '标签溢出时新标签的关闭按钮可点击');
    await waitFor(() => evaluate('document.querySelectorAll(".browser-tab").length === 8'), '关闭新标签页');
    await evaluate('document.querySelector(' + JSON.stringify('.browser-tab[data-page-id="' + originalTab + '"] .title') + ').click()');
    await waitFor(() => evaluate('document.querySelector(".browser-address input")?.value === ' + JSON.stringify(fixture + '/')), '切回原标签页保留原网址');
    assert.equal(await evaluate('Boolean(document.querySelector("[data-rail-view=external-browser-tabs]"))'), false);
    await checkWorkspaceThemes(evaluate, request);
    await checkWorkspaceTypography(evaluate, request);
    await evaluate('document.querySelector(".composer .configure-model").click()');
    await waitFor(() => evaluate('Boolean(document.querySelector("[data-preset-id=deepseek]"))'), '打包的提供商目录');
    await closeWorkbench();
  } catch (error) {
    if (stderr) process.stderr.write(stderr);
    throw error;
  } finally {
    site.closeAllConnections();
    site.close();
    socket?.close();
    if (child.exitCode === null && child.signalCode === null) child.kill('SIGTERM');
    if (!await Promise.race([closed.then(() => true), delay(2500, false, { ref: false })])) {
      if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL');
      await closed;
    }
  }
}

{
  // Stop the isolated runtime first. Windows may retain Chromium file handles
  // briefly after exit. Preserve the original failure if cleanup also fails.
  await using cleanup = new AsyncDisposableStack();
  cleanup.defer(() => rm(temp, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 }));
  cleanup.defer(() => {
    if (existsSync(join(env.MOKREW_DATA_DIR, 'run/runtime.json'))) call('stop', '--json');
  });
  checkFileAssociations();
  const manifest = JSON.parse(readFileSync(join(program, 'package.json'), 'utf8'));
  const chromeExtension = JSON.parse(readFileSync(join(program, 'node_modules/@mokrew/growth.browser/assets/chrome-extension/manifest.json'), 'utf8'));
  assert.equal(chromeExtension.name, 'Mokrew');
  assert.ok(chromeExtension.permissions.includes('nativeMessaging'));
  assert.equal(JSON.parse(call('version', '--json')), manifest.version);
  if (process.env.MOKREW_BUILD_NUMBER) {
    assert.equal(manifest.build, Number(process.env.MOKREW_BUILD_NUMBER));
    assert.equal(JSON.parse(call('version', '--diagnostic', '--json')), manifest.version + '.' + manifest.build);
  }
  assert.match(call('provider', '--help'), /provider link/u);
  assert.throws(() => call('status', '--json'), /运行端未启动/);
  assert.match(call('tui', '--help'), /交互式终端工作台/u);
  await checkDesktop('desktop', undefined, { mode: '0' });
  await checkTui();
  await checkTui(true);
  await checkDesktop('persistent', undefined, { show: true, dismiss: true });
  const previous = await checkDesktop('persistent', { side: 1 }, { show: true });
  await checkDesktop('persistent', { side: 2, previous });
  await checkDesktop('persistent', { previous });
  console.log('已验证会话树与会话详情分别最大化退出，重开后保持左右位置和分隔线宽度。');
  await checkDesktop('persistent', undefined, { mode: '1', show: true });
  assert.equal(JSON.parse(call('status', '--json')).runtime.mode, 'persistent', '桌面退出后显式启动的运行端继续在线');
  assert.equal(JSON.parse(call('stop', '--json')).stopped, true);
  console.log(`已验证 ${commands.join(' / ')}、TUI 和桌面启动。`);
}
