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
import { execFile } from 'node:child_process';
import { accessSync, constants, readdirSync, realpathSync, statSync } from 'node:fs';
import { homedir, hostname, release } from 'node:os';
import { basename, delimiter, dirname, isAbsolute, join, normalize } from 'node:path';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';
import type { ProgramKind, ProgramLocation, ProgramProbe, ProgramSource, ShellKind, ShellLaunch } from '@mokrew/contracts/programs';
import { processes } from './processes.js';

const runFile = promisify(execFile);
const windows = process.platform === 'win32';
const mac = process.platform === 'darwin';
const systemRoot = process.env.SystemRoot || 'C:\\Windows';
const shellNames = ['sh', 'bash', 'zsh', 'dash', 'ksh', 'fish', 'ash'];
const pathKey = (env: NodeJS.ProcessEnv) => windows ? Object.keys(env).find(key => key.toLowerCase() === 'path') ?? 'Path' : 'PATH';
const systemBins = windows ? [] : mac ? ['/opt/homebrew/bin', '/usr/local/bin', '/usr/bin', '/bin'] : ['/usr/local/bin', '/usr/bin', '/bin'];
const chromeApp = 'Contents/MacOS';
const chromePlatforms = mac
  ? ['/Applications', join(homedir(), 'Applications')].flatMap(root => ['Google Chrome', 'Chromium']
    .map(name => join(root, name + '.app', chromeApp, name)))
  : windows
    ? [...new Set([process.env.ProgramFiles, process.env['ProgramFiles(x86)'], process.env.LOCALAPPDATA].filter((root): root is string => !!root))]
      .map(root => join(root, 'Google', 'Chrome', 'Application', 'chrome.exe'))
    : ['/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/chromium-browser'];

function executable(path: string): boolean {
  if (!isAbsolute(path) || path.includes('\0')) return false;
  try {
    if (!statSync(path).isFile()) return false;
    if (!windows) accessSync(path, constants.X_OK);
    return true;
  } catch { return false }
}

function versions(root: string | undefined, pattern: RegExp): string[] {
  if (!root || !isAbsolute(root)) return [];
  try {
    return readdirSync(root).filter(name => pattern.test(name))
      .sort((a, b) => b.localeCompare(a, 'en', { numeric: true })).map(name => join(root, name));
  } catch { return [] }
}

export function programCandidates(kind: ProgramKind): ProgramLocation[] {
  const locations: ProgramLocation[] = [];
  const seen = new Set<string>();
  const paths = (process.env[pathKey(process.env)] ?? '').split(delimiter)
    .map(directory => windows ? directory.replace(/^"|"$/gu, '') : directory).filter(isAbsolute);
  const add = (path: string | undefined, source: ProgramSource) => {
    if (!path || !executable(path)) return;
    let real: string;
    try { real = realpathSync(path) } catch { return }
    // Invoking a shell through a different name can change how it interprets commands.
    const key = kind === 'shell' ? real + '\0' + basename(path).toLowerCase() : real;
    const identity = windows ? key.toLowerCase() : key;
    if (seen.has(identity)) return;
    seen.add(identity);
    locations.push({ path: normalize(path), source });
  };
  const onPath = (names: string[]) => {
    for (const directory of paths) for (const name of names) add(join(directory, name), 'path');
  };
  if (kind === 'node') {
    const name = windows ? 'node.exe' : 'node';
    onPath([name]);
    if (!process.versions.electron) add(process.execPath, 'runtime');
    for (const root of [process.env.NVM_BIN, process.env.NVM_SYMLINK]) if (root) add(join(root, name), 'environment');
    const bins = windows ? [process.env.ProgramFiles && join(process.env.ProgramFiles, 'nodejs')]
      : [...systemBins, join(homedir(), '.local', 'bin'), join(homedir(), '.volta', 'bin')];
    for (const directory of bins) if (directory) add(join(directory, name), 'system');
    for (const directory of versions(process.env.NVM_HOME, /^v\d+\.\d+\.\d+$/u)) add(join(directory, name), 'environment');
    if (!windows) {
      const nvm = join(process.env.NVM_DIR || join(homedir(), '.nvm'), 'versions', 'node');
      const fnm = (process.env.FNM_DIR ? [process.env.FNM_DIR] : [join(homedir(), '.local', 'share', 'fnm'),
        ...(mac ? [join(homedir(), 'Library', 'Application Support', 'fnm')] : [])]);
      for (const directory of versions(nvm, /^v\d+\.\d+\.\d+$/u)) add(join(directory, 'bin', name), 'environment');
      for (const root of fnm) for (const directory of versions(join(root, 'node-versions'), /^v\d+\.\d+\.\d+$/u)) {
        add(join(directory, 'installation', 'bin', name), 'environment');
      }
      if (mac) for (const root of ['/opt/homebrew/opt', '/usr/local/opt']) {
        for (const directory of versions(root, /^node@\d+$/u)) add(join(directory, 'bin', name), 'system');
      }
    }
  } else if (kind === 'shell') {
    add(windows ? process.env.ComSpec : process.env.SHELL, 'environment');
    if (windows) {
      add(join(systemRoot, 'System32', 'cmd.exe'), 'system');
      add(join(systemRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'), 'system');
      onPath(['pwsh.exe', 'bash.exe']);
    } else {
      add('/bin/sh', 'system');
      for (const directory of systemBins) for (const name of shellNames) add(join(directory, name), 'system');
      onPath(shellNames);
    }
  } else if (kind === 'qpdf') {
    const binary = windows ? 'qpdf.exe' : 'qpdf';
    add(process.env.MOKREW_QPDF, 'environment');
    onPath([binary]);
    for (const directory of systemBins) add(join(directory,binary),'system');
    if (process.platform === 'linux' || mac && Number.parseInt(release(), 10) >= 24) {
      add(fileURLToPath(new URL('../qpdf/bin/qpdf', import.meta.url)), 'runtime');
    }
    if (windows) add(fileURLToPath(new URL('../qpdf/qpdf.exe', import.meta.url)), 'runtime');
  } else if (kind === 'verapdf') {
    const names = windows ? ['verapdf.exe', 'verapdf.bat', 'verapdf.cmd'] : ['verapdf'];
    add(process.env.MOKREW_VERAPDF, 'environment');
    onPath(names);
    const bin = [...systemBins, join(homedir(), 'veraPDF'), ...(mac ? ['/Applications/veraPDF'] : [])];
    if (windows) for (const directory of [process.env.ProgramFiles, process.env['ProgramFiles(x86)']]) {
      if (directory) bin.push(join(directory, 'veraPDF'));
    }
    for (const directory of bin) {
      for (const name of names) add(join(directory, name), 'system');
    }
  } else {
    const configured = process.env.MOKREW_CHROME;
    if (configured) {
      if (isAbsolute(configured)) add(configured, 'environment');
      else for (const directory of paths) add(join(directory, configured), 'environment');
    }
    for (const candidate of chromePlatforms) add(candidate, 'system');
    onPath(windows ? ['chrome.exe', 'chromium.exe'] : ['google-chrome', 'chromium', 'chromium-browser']);
  }
  return locations;
}

async function probe(path: string, args: string[], signal: AbortSignal, extra?: Record<string, string>, timeout = 2500): Promise<string> {
  const env = Object.fromEntries(['PATH', 'Path', 'SystemRoot', 'WINDIR', 'HOME', 'USERPROFILE', 'TEMP', 'TMP', 'TMPDIR']
    .map(key => [key, process.env[key]]));
  if (process.platform === 'win32' && /\.(?:bat|cmd)$/iu.test(path)) {
    const cancel = AbortSignal.any([signal, AbortSignal.timeout(timeout)]);
    const { child, close } = processes.openPipe(path, args, homedir(), { ...env, ...extra });
    cancel.addEventListener('abort', close, { once: true });
    child.stdin.end();
    let stdout = '', stderr = '', bytes = 0;
    const collect = (chunk: Buffer, stream: 'stdout' | 'stderr') => {
      bytes += chunk.length;
      if (bytes > 32_768) { void close(); return }
      if (stream === 'stdout') stdout += chunk.toString('utf8');
      else stderr += chunk.toString('utf8');
    };
    child.stdout.on('data', (chunk: Buffer) => collect(chunk, 'stdout'));
    child.stderr.on('data', (chunk: Buffer) => collect(chunk, 'stderr'));
    try {
      const code = await new Promise<number | null>((resolve, reject) => {
        child.once('error', reject);
        child.once('close', resolve);
      });
      cancel.throwIfAborted();
      if (code !== 0 || bytes > 32_768) throw new Error('程序版本检查失败');
      return stdout.trim() || stderr.trim();
    } finally { cancel.removeEventListener('abort', close) }
  }
  const { stdout, stderr } = await runFile(path, args, {
    cwd: homedir(), env: { ...env, ...extra }, signal, windowsHide: true, timeout,
    killSignal: 'SIGKILL', maxBuffer: 32_768, encoding: 'utf8',
  });
  return stdout.trim() || stderr.trim();
}

function fields(input: unknown): input is Record<string, unknown> {
  return input !== null && typeof input === 'object' && !Array.isArray(input);
}

async function nodeInfo(path: string, signal: AbortSignal): Promise<Omit<ProgramProbe, 'path'>> {
  try {
    const output = await probe(path, ['--permission', '-p',
      'JSON.stringify({version:process.versions.node,isolated:Number(process.versions.node.split(".")[0])>=26&&typeof process.permission?.has==="function"&&["net","fs.write","child"].every(scope=>!process.permission.has(scope))})'], signal);
    const value: unknown = JSON.parse(output);
    if (fields(value) && typeof value.version === 'string' && /^\d+\.\d+\.\d+(?:[-+][\w.-]+)?$/u.test(value.version)) {
      return { version: value.version, isolated: value.isolated === true };
    }
  } catch { signal.throwIfAborted() }
  const version = /^v(\d+\.\d+\.\d+(?:[-+][\w.-]+)?)\s*$/u.exec(await probe(path, ['--version'], signal))?.[1];
  return version ? { version, isolated: false } : { problem: 'unrecognized' };
}

function cmdLines(source: string): string {
  let quoted = false;
  let output = '';
  for (let index = 0; index < source.length; index += 1) {
    const char = source.charAt(index);
    const next = source[index + 1];
    if (char === '^' && !quoted && next !== undefined) {
      index += 1;
      if (next === '\r' && source[index + 1] === '\n') index += 1;
      if (next !== '\r' && next !== '\n') output += char + next;
    } else if (char === '"') {
      quoted = !quoted;
      output += char;
    } else if (!quoted && (char === '\r' || char === '\n')) {
      if (char === '\r' && next === '\n') index += 1;
      const following = source.slice(index + 1).trimStart();
      const preceding = output.trimEnd();
      if (preceding && following) output += /[&|(]$/u.test(preceding) || /^\)|^else\b/iu.test(following) ? ' ' : ' & ';
    } else output += char;
  }
  return output;
}

function commandArgs(shell: ShellKind, command: string): string[] {
  if (shell === 'cmd') {
    const codePage = join(systemRoot, 'System32', 'chcp.com');
    return ['/d', '/v:off', '/s', '/c', '""' + codePage + '" 65001 >nul 2>&1 & ' + cmdLines(command) + '"'];
  }
  if (shell === 'powershell') {
    // Parse the requested script independently so its using statements and param block stay at the start.
    const source = Buffer.from(command + '\nif (-not $?) { exit 1 }', 'utf8').toString('base64');
    const script = "[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)\n$OutputEncoding = [Console]::OutputEncoding\n" +
      ". ([ScriptBlock]::Create([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('" + source + "'))))";
    return ['-NoLogo', '-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')];
  }
  return ['-c', command];
}

async function shellInfo(path: string, signal: AbortSignal): Promise<Omit<ProgramProbe, 'path'>> {
  const name = basename(path).toLowerCase().replace(/\.exe$/u, '');
  if (windows && name === 'cmd') {
    const version = /\d+(?:\.\d+){2,}/u.exec(await probe(path, ['/d', '/c', 'ver'], signal))?.[0];
    return version ? { version, shell: 'cmd' } : { problem: 'unrecognized' };
  }
  if (name === 'powershell' || name === 'pwsh') {
    const version = /^\d+(?:\.\d+){1,}(?:[-+][\w.-]+)?$/u.exec(await probe(path,
      commandArgs('powershell', '$PSVersionTable.PSVersion.ToString()'), signal, undefined, 6000))?.[0];
    return version ? { version, shell: 'powershell' } : { problem: 'unrecognized' };
  }
  if (!shellNames.includes(name)) return { problem: 'unrecognized' };
  const answer = await probe(path, commandArgs('posix', "printf '%s\\n' mokrew-shell"), signal);
  if (answer.split('\n')[0] !== 'mokrew-shell') return { problem: 'unrecognized' };
  try {
    const version = /\d+(?:\.\d+){1,}/u.exec(await probe(path, ['--version'], signal))?.[0];
    return { ...(version !== undefined && { version }), shell: 'posix' };
  } catch { signal.throwIfAborted(); return { shell: 'posix' } }
}

async function chromeInfo(path: string, signal: AbortSignal): Promise<Omit<ProgramProbe, 'path'>> {
  const versionOf = (output: string) => /(?:Google Chrome|Chromium)[^\r\n\d]*(\d+(?:\.\d+){2,})/iu.exec(output)?.[1];
  let version: string | undefined;
  if (mac && basename(dirname(path)) === 'MacOS' && basename(dirname(dirname(path))) === 'Contents') {
    const info = await probe('/usr/bin/plutil', ['-convert', 'json', '-o', '-', join(dirname(dirname(path)), 'Info.plist')], signal);
    const bundle: unknown = JSON.parse(info);
    if (!fields(bundle)) return { problem: 'unrecognized' };
    const name = bundle.CFBundleDisplayName ?? bundle.CFBundleName ?? '';
    if (bundle.CFBundleExecutable === basename(path) && typeof name === 'string' && typeof bundle.CFBundleShortVersionString === 'string' && /^(?:Google Chrome|Chromium|Chrome\b)/iu.test(name)) {
      version = /^\d+(?:\.\d+){2,}$/u.exec(bundle.CFBundleShortVersionString)?.[0];
    }
  } else if (windows) {
    const powershell = join(systemRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
    version = versionOf(await probe(powershell, commandArgs('powershell',
      '$v=(Get-Item -LiteralPath $env:MOKREW_PROGRAM).VersionInfo; $v.ProductName+" "+$v.ProductVersion'), signal, { MOKREW_PROGRAM: path }));
  } else version = versionOf(await probe(path, ['--version'], signal));
  return version ? { version } : { problem: 'unrecognized' };
}

async function qpdfInfo(path: string, signal: AbortSignal): Promise<Omit<ProgramProbe,'path'>> {
  const version = /^qpdf version (\d+\.\d+\.\d+)\b/u.exec(await probe(path,['--version'],signal))?.[1];
  return version ? {version} : {problem:'unrecognized'};
}

async function veraPdfInfo(path:string,signal:AbortSignal):Promise<Omit<ProgramProbe,'path'>> {
  const javaHome=process.env.JAVA_HOME;
  const environment=javaHome?{JAVA_HOME:javaHome}:undefined;
  const version=/^veraPDF (\d+\.\d+\.\d+)\b/imu.exec(await probe(path, ['--version'], signal, environment, 6000))?.[1];
  return version?{version}:{problem:'unrecognized'};
}
export async function inspectProgram(kind: ProgramKind, path: string, signal: AbortSignal): Promise<ProgramProbe> {
  signal.throwIfAborted();
  if (!isAbsolute(path) || path.includes('\0')) return { path, problem: 'notExecutable' };
  path = normalize(path);
  try { statSync(path) } catch { return { path, problem: 'missing' } }
  if (!executable(path)) return { path, problem: 'notExecutable' };
  try {
    const info = kind === 'qpdf' ? await qpdfInfo(path,signal)
      : kind === 'verapdf' ? await veraPdfInfo(path,signal)
      : await (kind === 'node' ? nodeInfo(path, signal) : kind === 'shell' ? shellInfo(path, signal) : chromeInfo(path, signal));
    const nodeCommand = kind === 'node' && (windows ? /^node\.exe$/iu.test(basename(path)) : basename(path) === 'node')
      && !dirname(path).includes(delimiter);
    return { path, ...info, ...(nodeCommand && { nodeCommand }) };
  } catch { signal.throwIfAborted(); return { path, problem: 'unrecognized' } }
}

export function shellLaunch(shell: ProgramProbe, node: ProgramProbe | undefined, command?: string): ShellLaunch {
  if (!shell.shell) throw new Error('Shell 未通过检查');
  const args = command === undefined ? [] : commandArgs(shell.shell, command);
  if (windows && command !== undefined) {
    const limit = shell.shell === 'cmd' ? 8191 : 32766;
    if (shell.path.length + args.join(' ').length + 3 > limit) {
      throw new Error('命令超过当前 Windows Shell 的长度上限，请拆分命令或通过文件执行脚本');
    }
  }
  const env = { ...process.env };
  delete env.MOKREW_RUNTIME_TOKEN;
  delete env.ELECTRON_RUN_AS_NODE;
  if (!windows) env.SHELL = shell.path;
  else if (shell.shell === 'cmd') env.ComSpec = shell.path;
  if (node) {
    const key = pathKey(env);
    const directory = dirname(node.path);
    const rest = (env[key] ?? '').split(delimiter).filter(item => item && (windows
      ? item.toLowerCase() !== directory.toLowerCase() : item !== directory));
    env[key] = [directory, ...rest].join(delimiter);
  }
  return { path: shell.path, args, env,
    windowsVerbatimArguments: windows && shell.shell === 'cmd' && command !== undefined };
}

export function programHost() { return { name: hostname(), platform: process.platform, arch: process.arch } }
