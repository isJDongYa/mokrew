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
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir, userInfo } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import { open as processes } from '../dist/tree/node_modules/@mokrew/sand.process/dist/index.js';
import { listPdfSystemFontCandidates } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/font/pdfSystemFonts.js';
import { userLocations } from '../dist/tree/node_modules/@mokrew/growth.workspaces/dist/user-locations.js';
import { openRuntimeChannel } from '../dist/tree/node_modules/@mokrew/tree/dist/runtime-channel.js';
import { startAskpass } from '../dist/tree/node_modules/@mokrew/tree/dist/ssh-transport.js';
import { windowsCommand } from '../scripts/cli-registration.mjs';

const run = promisify(execFile);
const windows = process.platform === 'win32';

test('the locked Tree includes desktop drivers only for its target', () => {
  const lock = JSON.parse(readFileSync(new URL('../dist/tree/tree-lock.json', import.meta.url), 'utf8'));
  const drivers = {
    darwin: ['computer-macos'],
    win32: ['computer-windows.ps1'],
    linux: ['computer-linux.py', 'computer-wayland.py'],
  };
  assert.equal(lock.target.platform, process.platform);
  assert.deepEqual(lock.packages['@mokrew/growth.computer'].files
    .filter(file => file.startsWith('dist/computer-')).map(file => file.slice(5)), drivers[process.platform]);
  const driver = readFileSync(new URL('../dist/tree/node_modules/@mokrew/growth.computer/dist/native.js', import.meta.url), 'utf8');
  for (const [platform, files] of Object.entries(drivers)) {
    for (const file of files) assert.equal(driver.includes(file), platform === process.platform);
  }
  assert.equal(lock.packages['@mokrew/tree'].files.includes('dist/ssh-askpass-windows.exe'), windows);
});

test('PDF standard and CJK fonts resolve within the host platform', () => {
  const file = '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/font/pdfSystemFonts.js';
  const code = readFileSync(new URL(file, import.meta.url), 'utf8');
  const markers = { darwin: '/System/Library/Fonts/', win32: 'SystemRoot', linux: '/usr/share/fonts/' };
  for (const [platform, marker] of Object.entries(markers)) assert.equal(code.includes(marker), platform === process.platform);
  const original = process.env.SystemRoot;
  if (windows) process.env.SystemRoot = 'D:\\Windows';
  try {
    const paths = listPdfSystemFontCandidates('Helvetica-Bold').map(font => font.path);
    if (windows) assert.deepEqual(paths, ['D:\\Windows\\Fonts\\arialbd.ttf']);
    else if (process.platform === 'darwin') assert.deepEqual(paths, ['/System/Library/Fonts/Supplemental/Arial Bold.ttf']);
    else assert.ok(paths.every(path => path.startsWith('/usr/share/fonts/')));
  } finally {
    if (original === undefined) delete process.env.SystemRoot;
    else process.env.SystemRoot = original;
  }
  const cjkPaths = listPdfSystemFontCandidates('STSong-Light').map(font => font.path);
  assert.ok(cjkPaths.length > 0);
  if (windows) assert.ok(cjkPaths.every(path => /\\Fonts\\/iu.test(path)));
  else {
    const prefix = process.platform === 'darwin' ? '/System/Library/Fonts/' : '/usr/share/fonts/';
    assert.ok(cjkPaths.every(path => path.startsWith(prefix)));
  }
});

test('the SSH helper relays Unicode prompts through authenticated local IPC', async () => {
  const prompt = '主机 "test" 的指纹是否可信？';
  const answer = '验证 测试 ✓';
  const helper = await startAskpass((value, kind) => {
    assert.equal(value, prompt);
    assert.equal(kind, 'confirm');
    return Promise.resolve(answer);
  });
  try {
    const untrusted = await openRuntimeChannel(helper.env.MOKREW_SSH_PROMPT_SOCKET);
    try {
      await assert.rejects(untrusted.call('prompt', { text: prompt, kind: 'confirm', token: 'invalid' }), /验证请求无效/u);
    } finally { untrusted.close() }
    const { stdout } = await run(helper.env.SSH_ASKPASS, [prompt], {
      env: { ...process.env, ...helper.env, SSH_ASKPASS_PROMPT: 'confirm' }, windowsHide: true, timeout: 10_000,
    });
    assert.equal(stdout, answer + '\n');
  } finally { helper.close() }
});

test('the Linux workspace picker loads relocated XDG folders without evaluating the file', {
  skip: process.platform !== 'linux',
}, t => {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-user-locations-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const before = process.env.XDG_CONFIG_HOME;
  process.env.XDG_CONFIG_HOME = root;
  t.after(() => {
    if (before === undefined) delete process.env.XDG_CONFIG_HOME;
    else process.env.XDG_CONFIG_HOME = before;
  });
  const config = ['XDG_DESKTOP_DIR="$HOME/桌面"', 'XDG_DOCUMENTS_DIR="/mnt/share/我的文档"',
    'XDG_DOWNLOAD_DIR="$UNDEFINED/downloads"', ''].join('\n');
  writeFileSync(join(root, 'user-dirs.dirs'), config);
  assert.deepEqual(userLocations(homedir()), {
    desktop: join(homedir(), '桌面'), documents: '/mnt/share/我的文档', downloads: join(homedir(), 'Downloads'),
  });
});

test('Windows launchers open installed entry points with Unicode paths', { skip: !windows }, async t => {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-shim-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const target = join(root, '命令 % & !.cmd');
  const launcher = join(root, 'mk.cmd');
  writeFileSync(target, '@echo off\r\nif "%~1"=="space argument" echo command-ok\r\n');
  writeFileSync(launcher, windowsCommand(target));
  const command = join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'cmd.exe');
  const { stdout } = await run(command, ['/d', '/v:off', '/s', '/c', '""' + launcher + '" "space argument""'],
    { windowsVerbatimArguments: true, windowsHide: true, timeout: 10_000 });
  assert.equal(stdout.trim(), 'command-ok');
});

// Use the installer's PowerShell path handling with a file-backed key. The test
// never opens the user's registry or broadcasts environment changes.
function isolateWindowsPath(root) {
  const preload = join(root, 'isolate-path.mjs');
  const key = `
    class TemporaryKey {
      [object] GetValue([string]$name, [object]$fallback, [string]$options) {
        if ($name -ne 'Path' -or $options -ne 'DoNotExpandEnvironmentNames') { throw 'Expected a raw PATH read' }
        if (![IO.File]::Exists($env:MOKREW_TEST_PATH)) { return $fallback }
        return [IO.File]::ReadAllText($env:MOKREW_TEST_PATH)
      }
      [string] GetValueKind([string]$name) { return 'ExpandString' }
      [void] SetValue([string]$name, [string]$value, [string]$kind) {
        if ($name -ne 'Path' -or $kind -ne 'ExpandString') { throw 'Expected an expandable PATH' }
        [IO.File]::WriteAllText($env:MOKREW_TEST_PATH, $value)
      }
      [void] DeleteValue([string]$name) {
        if ($name -ne 'Path') { throw 'Unexpected key' }
        [IO.File]::Delete($env:MOKREW_TEST_PATH)
      }
      [void] Dispose() {}
    }
  `;
  writeFileSync(preload, `
    import assert from 'node:assert/strict';
    import child from 'node:child_process';
    import { syncBuiltinESMExports } from 'node:module';
    import { homedir } from 'node:os';
    import { basename } from 'node:path';

    assert.equal(homedir(), process.env.MOKREW_TEST_HOME);
    const execute = child.execFileSync;
    child.execFileSync = (program, args, options) => {
      assert.equal(basename(program).toLowerCase(), 'powershell.exe');
      assert.equal(args.at(-2), '-Command');
      const [script] = args.at(-1).split('# Notify shell');
      const open = "[Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Environment', $true)";
      assert.ok(script.includes(open));
      const isolated = script.replace(open, '[TemporaryKey]::new()');
      assert.doesNotMatch(isolated, /CurrentUser|LocalMachine|HKCU|HKLM|SetEnvironmentVariable|Add-Type/i);
      return execute(program, [...args.slice(0, -1), ${JSON.stringify(key)} + isolated], options);
    };
    syncBuiltinESMExports();
  `);
  return ['--import', pathToFileURL(preload).href];
}

function cliFixture(t, linked = false) {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-cli-registration-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const home = join(root, "home ' 用户");
  const directory = join(home, '.local', 'bin');
  const bin = join(root, 'bundle');
  mkdirSync(home);
  mkdirSync(bin);
  for (const name of ['mokrew', 'mk']) {
    if (windows) writeFileSync(join(bin, name + '.cmd'), '@echo off\r\nif "%~1"=="space argument" echo command-ok\r\n');
    else writeFileSync(join(bin, name), '#!/bin/sh\nexit 0\n', { mode: 0o755 });
  }
  let installer = fileURLToPath(new URL('../scripts/cli-registration.mjs', import.meta.url));
  if (linked) {
    const link = join(root, windows ? 'linked scripts' : 'register.mjs');
    if (windows) {
      const original = join(root, 'scripts');
      mkdirSync(original);
      copyFileSync(installer, join(original, basename(installer)));
      symlinkSync(original, link, 'junction');
    } else symlinkSync(installer, link);
    installer = windows ? join(link, basename(installer)) : link;
  }
  const pathFile = join(root, 'user-path');
  const args = windows ? isolateWindowsPath(root) : [];
  const env = { ...process.env, HOME: home, USERPROFILE: home, ZDOTDIR: home, XDG_CONFIG_HOME: home,
    MOKREW_TEST_HOME: home, MOKREW_TEST_PATH: pathFile };
  const apply = (action, target = bin) => run(process.execPath, [...args, installer, action, target], {
    env: windows ? env : { ...env, PATH: (linked || action === 'uninstall' ? directory + ':' : '') + '/bin:/usr/bin' },
    timeout: windows ? 30_000 : 10_000,
  });
  return { root, home, directory, pathFile, apply };
}

test('CLI registration follows a linked installer and preserves an existing command path', async t => {
  const { root, directory, pathFile, apply } = cliFixture(t, true);
  const prior = [join(root, 'first'), '%USERPROFILE%\\.LOCAL\\BIN\\', join(root, 'last')].join(';');
  if (windows) writeFileSync(pathFile, prior);
  await apply('install');
  const entries = ['mokrew', 'mk'].map(name => join(directory, windows ? name + '.cmd' : name));
  for (const entry of entries) {
    assert.ok(existsSync(entry));
    if (windows) {
      const { stdout } = await run(join(process.env.SystemRoot, 'System32', 'cmd.exe'),
        ['/d', '/v:off', '/c', basename(entry), '"space argument"'],
        { cwd: directory, windowsVerbatimArguments: true, windowsHide: true, timeout: 10_000 });
      assert.equal(stdout.trim(), 'command-ok');
    }
  }
  if (windows) assert.equal(readFileSync(pathFile, 'utf8'), prior);
  await apply('uninstall');
  for (const entry of entries) assert.equal(existsSync(entry), false);
  if (windows) assert.equal(readFileSync(pathFile, 'utf8'), prior);
});

test('CLI removal cleans only its own path registration when the last entry leaves', async t => {
  const { root, home, directory, pathFile, apply } = cliFixture(t);
  const profile = windows ? pathFile : join(home, ({ zsh: '.zshrc', bash: '.bashrc', fish: 'fish/conf.d/mokrew.fish' })[
    basename(userInfo().shell ?? process.env.SHELL ?? 'sh')] ?? '.profile');
  if (!windows) mkdirSync(join(home, 'fish/conf.d'), { recursive: true });
  const prior = windows ? Array.from({ length: 60 }, (_, i) => '%USERPROFILE%\\other tools ' + i).join(';') : '# before\nexport CUSTOM=1';
  const after = windows ? ';' + join(root, 'added later') : '\n# after\n';
  if (windows) {
    await apply('install');
    assert.equal(readFileSync(profile, 'utf8'), directory);
    await apply('uninstall');
    assert.equal(existsSync(profile), false);
  }
  writeFileSync(profile, prior);
  await apply('install');
  await apply('install');
  const read = () => readFileSync(profile, 'utf8');
  const installed = read();
  if (windows) assert.equal(installed, prior + ';' + directory);
  else assert.equal(installed.split('# Mokrew command path').length, 2);
  await apply('uninstall', join(root, 'previous'));
  assert.ok(existsSync(join(directory, windows ? 'mk.cmd' : 'mk')));
  assert.equal(read(), installed);
  writeFileSync(profile, installed + after);
  await apply('uninstall');
  assert.equal(read(), prior + after);
  writeFileSync(profile, prior);
  await apply('install');
  const other = join(directory, windows ? 'my-command.cmd' : 'my-command');
  writeFileSync(other, 'other');
  await apply('uninstall');
  assert.equal(read(), installed);
  assert.equal(readFileSync(other, 'utf8'), 'other');
  rmSync(other);
  await apply('install');
  const modified = windows ? prior + ';' + directory.toUpperCase()
    : installed.replace('# End Mokrew', '# edited by user\n# End Mokrew');
  writeFileSync(profile, modified);
  await apply('uninstall');
  assert.equal(read(), modified);
});

test('Windows veraPDF is discoverable through its batch entry point', { skip: !windows }, async t => {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-verapdf-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const path = resolve(root, 'veraPDF 文档.bat');
  writeFileSync(path, '@echo off\r\nif "%~1"=="--version" echo veraPDF 1.30.3\r\n');
  const environment = processes();
  const before = process.env.MOKREW_VERAPDF;
  process.env.MOKREW_VERAPDF = path;
  t.after(() => {
    if (before === undefined) delete process.env.MOKREW_VERAPDF;
    else process.env.MOKREW_VERAPDF = before;
  });
  assert.deepEqual(environment.programCandidates('verapdf')[0], { path, source: 'environment' });
  const info = await environment.inspectProgram('verapdf', path, AbortSignal.timeout(10_000));
  assert.equal(info.version, '1.30.3');
});
