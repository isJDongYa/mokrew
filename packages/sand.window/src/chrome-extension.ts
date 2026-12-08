import { execFileSync } from 'node:child_process';
import { cpSync, existsSync, mkdirSync, renameSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';

const name = 'app.mokrew.browser';
const developmentName = name + '.dev';
const fixedQuote = (value: string) => "'" + value.replaceAll("'", "'\\''") + "'";
const batchQuote = (value: string) => '"' + value.replaceAll('%', '%%') + '"';

export function chromeCandidate(): boolean {
  const home = homedir();
  if (process.platform === 'darwin') return ['/Applications', join(home, 'Applications')].some(folder =>
    existsSync(join(folder, 'Google Chrome.app/Contents/MacOS/Google Chrome')) ||
    existsSync(join(folder, 'Chromium.app/Contents/MacOS/Chromium')));
  if (process.platform === 'win32') return [process.env.ProgramFiles, process.env['ProgramFiles(x86)'], process.env.LOCALAPPDATA]
    .some(folder => Boolean(folder && (existsSync(join(folder, 'Google/Chrome/Application/chrome.exe')) ||
      existsSync(join(folder, 'Chromium/Application/chrome.exe')))));
  if (!process.env.DISPLAY && !process.env.WAYLAND_DISPLAY) return false;
  const paths = [...(process.env.PATH ?? '').split(':').filter(folder => folder.startsWith('/')), '/opt/google/chrome'];
  return paths.some(folder => ['google-chrome', 'google-chrome-stable', 'chromium', 'chromium-browser', 'chrome']
    .some(program => existsSync(join(folder, program))));
}

export function prepareChromeExtension(source: string, directory: string, cli: string, extensionId: string) {
  if (!/^[a-p]{32}$/u.test(extensionId)) throw new Error('Chrome 扩展 ID 无效');
  const data = resolve(directory);
  const windows = process.platform === 'win32';
  const mac = process.platform === 'darwin';
  const development = data === join(homedir(), '.mokrew-dev');
  const host = development ? developmentName : name;
  const extension = join(data, 'profiles', 'chrome', 'Mokrew Extension');
  const runtime = join(data, 'profiles', 'chrome', 'native-messaging');
  mkdirSync(runtime, { recursive: true, mode: 0o700 });
  cpSync(source, extension, { recursive: true });
  const launcher = join(runtime, windows ? 'mokrew-browser.cmd' : 'mokrew-browser');
  const args = [process.execPath, cli, '--chrome-native', data, extensionId];
  const script = windows
    ? ['@echo off', 'setlocal DisableDelayedExpansion', 'set ELECTRON_RUN_AS_NODE=1',
      args.map(batchQuote).join(' ') + ' %*', 'exit /b %errorlevel%', ''].join('\r\n')
    : ['#!/bin/sh', 'export ELECTRON_RUN_AS_NODE=1', 'exec ' + args.map(fixedQuote).join(' ') + ' "$@"', ''].join('\n');
  const temporary = launcher + '.tmp';
  writeFileSync(temporary, script, { mode: 0o700 });
  renameSync(temporary, launcher);
  const manifest = {
    name: host, description: 'Mokrew Chrome connection', path: launcher, type: 'stdio',
    allowed_origins: ['chrome-extension://' + extensionId + '/'],
  };
  const settings = mac ? [
    join(homedir(), 'Library/Application Support/Google/Chrome'),
    join(homedir(), 'Library/Application Support/Google/ChromeForTesting'),
    join(homedir(), 'Library/Application Support/Chromium'),
  ] : ['google-chrome', 'google-chrome-for-testing', 'chromium'].map(browser =>
    join(process.env.CHROME_CONFIG_HOME || process.env.XDG_CONFIG_HOME || join(homedir(), '.config'), browser));
  if (process.env.CHROME_USER_DATA_DIR) settings.unshift(resolve(process.env.CHROME_USER_DATA_DIR));
  const payload = JSON.stringify(manifest, null, 2) + '\n';
  if (windows) {
    const path = join(runtime, host + '.json');
    writeFileSync(path, payload, { mode: 0o600 });
    const reg = join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'reg.exe');
    for (const browser of ['Google\\Chrome', 'Chromium']) execFileSync(reg, [
      'add', 'HKCU\\Software\\' + browser + '\\NativeMessagingHosts\\' + host, '/ve', '/t', 'REG_SZ', '/d', path, '/f',
    ], { windowsHide: true, stdio: 'ignore' });
  } else {
    for (const setting of settings) {
      const folder = join(setting, 'NativeMessagingHosts');
      mkdirSync(folder, { recursive: true, mode: 0o700 });
      writeFileSync(join(folder, host + '.json'), payload, { mode: 0o600 });
    }
  }
  return { path: extension, host };
}
