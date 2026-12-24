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
import { itemAt } from '@mokrew/contracts/field-values';
import { homedir } from 'node:os';
import { delimiter, dirname, join } from 'node:path';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import { checkedGit, uncheckedProgram } from './read-commands.js';
import type { NativeCall, NativeShellSyntax } from './native-shell-syntax.js';
import { gitDefaults, gitFlags, gitNullDevice, languageEnvironment, systemRoots } from './shell-policy.js';
import { diagnostic, ShellIssue } from './shell-diagnostic.js';
import { windowsGitRoots } from './windows-git.js';

const management = 'Microsoft.PowerShell.Management';
const utility = 'Microsoft.PowerShell.Utility';
const core = 'Microsoft.PowerShell.Core';
const psNames: Record<string, string> = {
  'get-location': 'Get-Location', pwd: 'Get-Location', gl: 'Get-Location',
  'set-location': 'Set-Location', cd: 'Set-Location', sl: 'Set-Location', chdir: 'Set-Location',
  'get-childitem': 'Get-ChildItem', gci: 'Get-ChildItem', ls: 'Get-ChildItem', dir: 'Get-ChildItem',
  'get-content': 'Get-Content', gc: 'Get-Content', cat: 'Get-Content', type: 'Get-Content',
  'get-item': 'Get-Item', gi: 'Get-Item', 'test-path': 'Test-Path', 'resolve-path': 'Resolve-Path',
  'get-date': 'Get-Date', 'get-command': 'Get-Command', gcm: 'Get-Command',
  'get-culture': 'Get-Culture', 'get-uiculture': 'Get-UICulture',
  'select-object': 'Select-Object', select: 'Select-Object', 'select-string': 'Select-String', sls: 'Select-String',
  'sort-object': 'Sort-Object', sort: 'Sort-Object', 'where-object': 'Where-Object', where: 'Where-Object',
  'get-process': 'Get-Process', gps: 'Get-Process',
  'measure-object': 'Measure-Object', measure: 'Measure-Object', 'write-output': 'Write-Output',
  echo: 'Write-Output', 'out-string': 'Out-String', 'get-filehash': 'Get-FileHash',
};
const psUtility = new Set(['Get-Date', 'Get-Culture', 'Get-UICulture', 'Select-Object', 'Select-String', 'Sort-Object',
  'Measure-Object', 'Write-Output', 'Out-String', 'Get-FileHash']);
const cmdBuiltins = new Set(['cd', 'chdir', 'dir', 'type', 'ver', 'echo', 'echo.', 'cls']);
const shellUtilities = new Set(['where', 'where.exe', 'whoami', 'whoami.exe', 'hostname', 'hostname.exe', 'findstr', 'findstr.exe']);
const windowsQueries = new Set(['tasklist', 'netstat', 'fc', 'systeminfo']);

function safeUtility(files: FileEnvironment, name: string, args: string[]): string | undefined {
  const command = name.replace(/\.exe$/u, '');
  const ipconfig = command === 'ipconfig' && args.every(arg => /^\/(?:all|allcompartments|displaydns|\?)$/iu.test(arg));
  if (!shellUtilities.has(name) && !(process.platform === 'win32' && (windowsQueries.has(command) || ipconfig))) return;
  const path = process.platform === 'win32'
    ? join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', command + '.exe')
    : join('/usr/bin', command);
  try { if (files.statSync(path).isFile()) return path }
  catch { return }
  return undefined;
}

function psQualifiedName(name: string): string | undefined {
  const lowered = name.toLowerCase();
  const parts = lowered.split('\\');
  const key = itemAt(parts, parts.length - 1);
  const cmdlet = Object.hasOwn(psNames, key) ? psNames[key] : undefined;
  if (!cmdlet) return;
  const module = cmdlet === 'Get-Command' || cmdlet === 'Where-Object' ? core : psUtility.has(cmdlet) ? utility : management;
  if (parts.length > 1 && (parts.length !== 2 || parts[0] !== module.toLowerCase())) return;
  return module + '\\' + cmdlet;
}

function nativeGit(files: FileEnvironment, probe: ProcessEnvironment['probeCommand'], args: string[], cwd: string, compound: boolean,
  environment: ShellLaunch['env']): ShellLaunch {
  const { global, invocation, safeguards, worktree } = checkedGit(args.map(value =>
    ({ value, script: value, glob: false, mayBeOption: false })));
  const roots = process.platform === 'win32'
    ? windowsGitRoots().map(root => join(root, 'cmd', 'git.exe'))
    : systemRoots(environment, ['/usr/bin', '/opt/homebrew/bin', '/usr/local/bin']).map(root => join(root, 'git'));
  const path = roots.find(candidate => {
    try { return files.statSync(candidate).isFile() } catch { return false }
  });
  if (!path) throw new Error('未找到用于只读执行的系统 Git');
  const env: NodeJS.ProcessEnv = {
    HOME: homedir(), USERPROFILE: process.env.USERPROFILE, SystemRoot: process.env.SystemRoot,
    PATH: [dirname(path), ...(process.platform === 'win32'
      ? [join(process.env.SystemRoot ?? 'C:\\Windows', 'System32')] : ['/usr/bin', '/bin'])].join(delimiter),
    ...languageEnvironment(environment), GIT_CONFIG_NOSYSTEM: '1', GIT_CONFIG_GLOBAL: gitNullDevice, GIT_NO_LAZY_FETCH: '1',
    GIT_ALLOW_PROTOCOL: '', GIT_OPTIONAL_LOCKS: '0', GIT_TERMINAL_PROMPT: '0',
  };
  const globalArgs = global.map(arg => arg.value);
  const verb = invocation[0].value;
  const tail = invocation.slice(1).map(arg => arg.value);
  if (compound && verb === 'config') throw new Error('请单独执行只读 git config，或授权执行组合命令');
  if (worktree) {
    const result = probe(path, [...gitFlags, ...gitDefaults, ...globalArgs, 'config', '--includes',
      '--get-regexp', '^filter\\..*\\.(clean|process)$'], cwd, env, 2000);
    if (result === 0) throw new Error('Git 工作区配置了外部过滤器，需要授权执行');
    if (result !== 1) throw new Error('无法核对 Git 工作区配置');
  }
  if (verb === 'config') { delete env.GIT_CONFIG_NOSYSTEM; delete env.GIT_CONFIG_GLOBAL; }
  const operands = verb === 'stash' ? [itemAt(tail, 0), '--no-ext-diff', '--no-textconv', ...tail.slice(1)] : [...safeguards, ...tail];
  return { path, env, args: [...gitFlags, ...(verb === 'config' ? [] : gitDefaults), ...globalArgs, verb, ...operands] };
}

const isGit = (call: NativeCall) => /^(?:git|git\.exe)$/iu.test(call.words[0] ?? '');
const changesDirectory = (kind: 'cmd' | 'powershell', program: string) => kind === 'cmd'
  ? /^(?:cd|chdir)$/iu.test(program)
  : psQualifiedName(program) === management + '\\Set-Location';

function nativeInvocation(kind: 'cmd' | 'powershell', path: string, args: string[] = []): string {
  const quote = kind === 'powershell'
    ? (value: string) => "'" + value.replaceAll("'", "''") + "'"
    : (value: string) => '"' + value.replace(/\\+$/u, ending => ending + ending) + '"';
  if (args.some(arg => !arg || /["\r\n]/u.test(arg) || kind === 'cmd' && arg.includes('%'))) {
    throw new Error('组合命令中的 Git 参数需要单独执行或授权');
  }
  return (kind === 'powershell' ? '& ' : '') + [path, ...args].map(quote).join(' ');
}

export function checkNativeShell(files: FileEnvironment, probe: ProcessEnvironment['probeCommand'],
  kind: 'cmd' | 'powershell', syntax: NativeShellSyntax, source: string, cwd: string,
  buildCommand: (command: string) => ShellLaunch, environment: ShellLaunch['env']): ShellLaunch {
  const issue = syntax.uncertainty ?? syntax.unsupported;
  const write = syntax.writes[0];
  if (write) throw new ShellIssue('write', '输出重定向到 ' + (write.path ?? '动态路径') + ' 需要授权', write.line);
  if (issue) throw new ShellIssue(issue.kind, issue.message, issue.line);
  if (!syntax.checkedStructure || !syntax.calls.length) throw new Error('当前 Shell 结构未确认为只读');
  function git(args: string[], line: number, compound: boolean) {
    try { return nativeGit(files, probe, args, cwd, compound, environment) }
    catch (error) {
      const failure = diagnostic(error, line);
      throw new ShellIssue(failure.kind, failure.message, failure.line);
    }
  }
  const [first] = syntax.calls;
  if (syntax.singleCommand && first && isGit(first)) {
    const args = first.words.slice(1);
    if (args.every((word): word is string => word !== null)) return git(args, first.line, false);
  }
  if (syntax.calls.some(isGit) && syntax.calls.some(call => changesDirectory(kind, call.words[0] ?? ''))) {
    throw new Error('请用 git -C 指定 Git 目录，或授权执行带目录切换的组合命令');
  }
  let script = source;
  let gitEnv: NodeJS.ProcessEnv | undefined;
  for (const call of [...syntax.calls].sort((a, b) => b.start - a.start)) {
    const [program, ...args] = call.words;
    if (!program || !args.every((arg): arg is string => arg !== null)) throw new ShellIssue('dynamic', '参数无法确认为静态值', call.line);
    if (isGit(call)) {
      const plan = git(args, call.line, true);
      gitEnv = Object.fromEntries(Object.entries(plan.env).filter(([name]) => name.startsWith('GIT_')));
      script = script.slice(0, call.start) + nativeInvocation(kind, plan.path, plan.args) + script.slice(call.end);
      continue;
    }
    const name = program.toLowerCase();
    const cmdlet = kind === 'powershell' ? psQualifiedName(program) : undefined;
    if (cmdlet) {
      if (args.some(arg => /^(?:[a-z][\w-]{1,}:|[^\\]+::)/iu.test(arg ?? ''))) {
        throw new ShellIssue('unsupported', 'PowerShell 提供程序路径需要授权', call.line);
      }
      script = script.slice(0, call.start) + cmdlet + script.slice(call.headEnd);
      continue;
    }
    const literalHead = source.slice(call.start, call.headEnd).toLowerCase() === name;
    if (kind === 'cmd' && literalHead && (cmdBuiltins.has(name) || (name === 'date' || name === 'time') &&
      args.length === 1 && /^\/[t?]$/iu.test(itemAt(args, 0)))) continue;
    const executable = safeUtility(files, name, args);
    if (executable) {
      script = script.slice(0, call.start) + nativeInvocation(kind, executable) + script.slice(call.headEnd);
      continue;
    }
    throw uncheckedProgram(program, call.line);
  }
  if (kind === 'powershell') {
    const bootstrap = [
      "$PSModuleAutoLoadingPreference = 'None'",
      ...[management, utility].map(module => "Microsoft.PowerShell.Core\\Import-Module -Name ([IO.Path]::Combine($PSHOME, 'Modules', '" + module + "')) -ErrorAction Stop"),
    ].join('\n');
    script = bootstrap + '\n' + script;
  }
  const launch = buildCommand(script);
  if (!gitEnv) return launch;
  const filtered = Object.entries(launch.env).filter(([name]) => !/^GIT_/iu.test(name));
  return { ...launch, env: { ...Object.fromEntries(filtered), ...gitEnv } };
}
