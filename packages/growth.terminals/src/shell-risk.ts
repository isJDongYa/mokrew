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
import { optionalField } from '@mokrew/contracts/field-values';
import { basename } from 'node:path';
import type { ShellKind } from '@mokrew/contracts/programs';
import { errorText, type CommandDiagnostic } from '@mokrew/contracts/schema';
import { parseCmd } from './cmd-syntax.js';
import type { NativeShellSyntax } from './native-shell-syntax.js';
import { parseShell, readWord, type ParsedShell } from './shell-syntax.js';

type Words = readonly (string | undefined)[];
export type Risk = { action: 'block' | 'confirm' | 'unparsed'; diagnostic: CommandDiagnostic };
interface Inspection { parsed?: ParsedShell; risk?: Risk }

const block = (message: string): Risk => ({ action: 'block', diagnostic: { kind: 'risk', message } });
const confirm = (message: string): Risk => ({ action: 'confirm', diagnostic: { kind: 'risk', message } });
const atLine = (risk: Risk, line: number): Risk => ({ ...risk, diagnostic: { ...risk.diagnostic, line } });
const shellNames = new Set(['sh', 'bash', 'zsh', 'dash', 'ksh', 'fish', 'pwsh', 'powershell', 'cmd']);
const diskTools = new Set(['mke2fs', 'mkntfs', 'newfs', 'format-volume', 'clear-disk', 'remove-partition']);
const systemCommands = new Set(['shutdown', 'reboot', 'halt', 'poweroff', 'stop-computer', 'restart-computer',
  'init', 'telinit', 'diskpart', 'shred', 'srm']);
const nameOf = (word: string) => basename(word.replaceAll('\\', '/')).replace(/\.(?:exe|cmd|bat)$/iu, '').toLowerCase();
const rawDevice = (path: string) => /^(?:\/dev\/(?:r?disk|[hsv]d|xvd|nvme|mmcblk|loop|md\d|mapper\/)|\/\/[.?]\/physicaldrive)/iu
  .test(path.replaceAll('\\', '/'));
const systemRoot = (path: string) => /^(?:\/+|\/(?:system|boot|etc|usr|bin|sbin|dev|var|library)\/?|[a-z]:(?:\/(?:windows|program files(?: \(x86\))?|programdata))?\/?)$/iu
  .test(path.replaceAll('\\', '/'));

function strongest(current: Risk | undefined, next: Risk | undefined): Risk | undefined {
  const priority = { unparsed: 1, confirm: 2, block: 3 };
  if (!current) return next;
  return next && priority[next.action] > priority[current.action] ? next : current;
}

function optionPrefix(args: Words): Words {
  const end = args.indexOf('--');
  return end < 0 ? args : args.slice(0, end);
}

function shortFlag(args: Words, letters: string): boolean {
  return args.some(arg => arg && /^-[a-z]+$/iu.test(arg) && [...arg.slice(1)].some(letter => letters.includes(letter)));
}

function commandStart(args: Words, optionValues: ReadonlySet<string>): number {
  let index = 0;
  while (args[index]?.startsWith('-')) {
    const option = args[index++];
    if (option === undefined || option === '--') break;
    if (optionValues.has(option)) index += 1;
  }
  return index;
}

function removal(name: string, args: Words): Risk | undefined {
  const options = optionPrefix(args);
  const lower = options.map(value => value?.toLowerCase());
  const posix = name === 'rm' || name === 'rmdir';
  const nativeFlag = (flag: string) => lower.some(arg => arg && /^-[a-z]+$/u.test(arg) && flag.startsWith(arg.slice(1)));
  const recursive = (posix && shortFlag(options, 'rR')) || lower.some(arg =>
    arg === '--recursive' || arg === '/s') || nativeFlag('recurse');
  const force = (posix && shortFlag(options, 'f')) || lower.some(arg =>
    arg === '--force' || arg === '--interactive=never' || arg === '/q' ||
    (name === 'del' || name === 'erase') && arg === '/f') || nativeFlag('force');
  if (recursive && force) return block('禁止强制递归删除');
  if (args.some(arg => arg && systemRoot(arg))) return block('禁止删除系统目录或磁盘根目录');
  if (args.includes(undefined)) return confirm('无法核实删除命令的参数，需要单次授权');
  if (recursive || force) return confirm('递归或强制删除需要单次授权');
  return undefined;
}

const gitValues = new Set(['-C', '-c', '--git-dir', '--work-tree', '--namespace', '--config-env']);
const elevateValues = new Set(['-u', '-g', '-h', '-p', '-C', '-D', '-R', '-T', '-r', '-t',
  '--user', '--group', '--host', '--prompt', '--chdir', '--chroot', '--command-timeout', '--role', '--type']);
const envValues = new Set(['-u', '-C', '--unset', '--chdir']);
const xargsValues = new Set(['-a', '-d', '-E', '-I', '-L', '-n', '-P', '-s', '--arg-file', '--delimiter', '--eof',
  '--replace', '--max-lines', '--max-args', '--max-procs', '--max-chars']);
const forwardingOptions = new Map([
  ['command', new Set<string>()], ['exec', new Set(['-a'])], ['nohup', new Set<string>()], ['time', new Set<string>()],
  ['nice', new Set(['-n', '--adjustment'])], ['timeout', new Set(['-s', '-k', '--signal', '--kill-after'])],
  ['stdbuf', new Set(['-i', '-o', '-e', '--input', '--output', '--error'])], ['busybox', new Set<string>()], ['toybox', new Set<string>()],
]);

function gitRisk(args: Words): Risk | undefined {
  const [verb, ...rest] = args.slice(commandStart(args, gitValues));
  const options = optionPrefix(rest);
  if (verb === 'push' && (shortFlag(options, 'f') || shortFlag(options, 'd') ||
      options.some(arg => arg?.startsWith('+') || arg === '--force' || arg === '--delete' ||
        arg === '--mirror' || arg?.startsWith('--force-with-lease') || arg?.startsWith('--force-if-includes')))) {
    return confirm('覆盖或删除远端 Git 引用需要单次授权');
  }
  if (verb === 'reset' && options.includes('--hard') ||
      verb === 'clean' && (options.includes('--force') || shortFlag(options, 'f')) &&
        !options.includes('--dry-run') && !shortFlag(options, 'n') ||
      verb === 'branch' && shortFlag(options, 'D') ||
      verb === 'checkout' && (shortFlag(options, 'f') || options.includes('--force'))) {
    return confirm('丢弃 Git 工作内容需要单次授权');
  }
  return undefined;
}

function inspectCall(words: Words, depth: number): Risk | undefined {
  if (!words.length) return;
  if (depth > 12) return confirm('无法核实多层命令调用');
  const [program, ...args] = words;
  if (program === undefined) return confirm('无法核实动态指定的命令');
  const name = nameOf(program);
  if (['rm', 'rmdir', 'remove-item', 'ri', 'rd', 'del', 'erase'].includes(name)) return removal(name, args);
  if (diskTools.has(name) || name === 'mkfs' || name.startsWith('mkfs.') || name.startsWith('newfs_') ||
      name === 'format' && (process.platform === 'win32' || args.some(arg => /^[a-z]:$/iu.test(arg ?? ''))) ||
      name === 'diskutil' && /^(?:erasedisk|erasevolume|partitiondisk|zerodisk|secureerase)$/iu.test(args[0] ?? '') ||
      name === 'wipefs' && args.some(arg => /^-(?:[af]+|o.*)$|^--(?:all|offset(?:=.*)?)$/u.test(arg ?? '')) ||
      name === 'parted' && args.some(arg => /^(?:mklabel|mkpart|rm|resizepart)$/u.test(arg ?? ''))) {
    return block('禁止格式化、擦除或重分区磁盘');
  }
  if (name === 'dd') {
    const output = args.find(arg => arg?.startsWith('of='))?.slice(3);
    if (output && rawDevice(output)) return block('禁止写入原始块设备');
    if (output || args.includes(undefined)) return confirm('使用 dd 覆盖输出需要单次授权');
  }
  if (['tee', 'truncate', 'set-content', 'out-file', 'clear-content', 'add-content'].includes(name) &&
      args.some(path => path && rawDevice(path)) ||
      ['cp', 'mv', 'install'].includes(name) && rawDevice(args.at(-1) ?? '')) {
    return block('禁止写入原始块设备');
  }
  if (name === 'git') return gitRisk(args);
  if (name === 'sudo' || name === 'doas') {
    return strongest(confirm('提升系统权限需要单次授权'), inspectCall(args.slice(commandStart(args, elevateValues)), depth + 1));
  }
  if (name === 'su' || name === 'runas') {
    const script = args.findIndex(arg => arg === '-c' || arg === '--command');
    const nested = script >= 0 ? inspectInline(args[script + 1], depth + 1) : undefined;
    return strongest(confirm('以其他用户执行命令需要单次授权'), nested);
  }
  const forward = forwardingOptions.get(name);
  if (forward) {
    if (name === 'command' && (args[0] === '-v' || args[0] === '-V')) return;
    const start = commandStart(args, forward);
    return inspectCall(args.slice(name === 'timeout' ? start + 1 : start), depth + 1);
  }
  if (name === 'env') {
    const inline = args.findIndex(arg => arg === '-S' || arg === '--split-string');
    if (inline >= 0) return inspectInline(args.slice(inline + 1).every(arg => arg !== undefined)
      ? args.slice(inline + 1).join(' ') : undefined, depth + 1);
    let index = commandStart(args, envValues);
    while (/^[A-Za-z_]\w*=/u.test(args[index] ?? '')) index += 1;
    return inspectCall(args.slice(index), depth + 1);
  }
  if (name === 'xargs') return inspectCall(args.slice(commandStart(args, xargsValues)), depth + 1);
  if (name === 'find') {
    let risk = args.includes('-delete') ? confirm('批量删除搜索结果需要单次授权') : undefined;
    for (let index = 0; index < args.length; index += 1) {
      if (!['-exec', '-execdir', '-ok', '-okdir'].includes(args[index] ?? '')) continue;
      const end = args.findIndex((arg, offset) => offset > index && (arg === ';' || arg === '+'));
      risk = strongest(risk, inspectCall(args.slice(index + 1, end < 0 ? undefined : end), depth + 1));
      if (end >= 0) index = end;
    }
    return risk;
  }
  if (shellNames.has(name)) {
    const powerShell = name === 'pwsh' || name === 'powershell';
    const nativeShell = powerShell || name === 'cmd';
    const commandOption = powerShell ? /^-(?:c|command|commandwithargs)$/iu
      : name === 'cmd' ? /^\/[ck]/iu : /^(?:-[a-z]*c[a-z]*|--command)$/iu;
    const inline = args.findIndex(arg => commandOption.test(arg ?? ''));
    if (inline >= 0) {
      const suffix = name === 'cmd' ? args[inline]?.slice(2) : undefined;
      const code = [...(suffix ? [suffix] : []), ...args.slice(inline + 1)];
      if (!nativeShell) return inspectInline(code[0], depth + 1);
      if (name === 'cmd' && code.every(arg => arg !== undefined)) return inspectNativeRisk('cmd', parseCmd(code.join(' ')), depth + 1);
      return code.every(arg => arg !== undefined) ? inspectInline(code.join(' '), depth + 1)
        : strongest(inspectInline(code[0], depth + 1), inspectCall(code, depth + 1) ?? confirm('无法核实内联 Shell 命令'));
    }
    if (powerShell) {
      const encoded = args.findIndex(arg => /^-(?:e|ec|enc|encodedcommand)$/iu.test(arg ?? ''));
      if (encoded >= 0) {
        const value = args[encoded + 1];
        const nested = value && /^[A-Za-z0-9+/=]+$/u.test(value)
          ? inspectInline(Buffer.from(value, 'base64').toString('utf16le'), depth + 1) : undefined;
        return strongest(confirm('执行编码的 Shell 指令需要单次授权'), nested);
      }
    }
    return confirm('启动子 Shell 或执行 Shell 脚本需要单次授权');
  }
  if (name === 'eval' || name === 'invoke-expression' || name === 'iex') {
    return strongest(confirm('求值 Shell 表达式需要单次授权'),
      inspectInline(args.every(arg => arg !== undefined) ? args.join(' ') : undefined, depth + 1));
  }
  if (name === 'source' || name === '.' || name === 'call') return confirm('加载 Shell 脚本需要单次授权');
  if (systemCommands.has(name) ||
      ['set-alias', 'new-alias', 'sal', 'nal', 'set-executionpolicy', 'set-date'].includes(name) ||
      name === 'fdisk' && !args.some(arg => arg === '-l' || arg === '--list') ||
      ['chmod', 'chown', 'chgrp'].includes(name) && (shortFlag(optionPrefix(args), 'R') || args.includes('--recursive')) ||
      name === 'date' && args.some((arg, index) => /^--set(?:=|$)|^-s/u.test(arg ?? '') ||
        /^\d{4,}(?:\.\d+)?$/u.test(arg ?? '') && !['-r', '-v', '-d', '--reference', '--date'].includes(args[index - 1] ?? ''))) {
    return confirm('修改系统状态需要单次授权');
  }
  return undefined;
}

function nativeSystemRisk(kind: Exclude<ShellKind, 'posix'>, words: Words): Risk | undefined {
  const [program, ...rawArgs] = words;
  if (!program) return;
  const name = nameOf(program);
  const args = rawArgs.map(arg => arg?.toLowerCase());
  if (kind === 'cmd' && name === 'format') return block('禁止格式化、擦除或重分区磁盘');
  if (kind === 'cmd' && (name === 'time' || name === 'date') && args.some(arg => arg !== '/t' && arg !== '/?') ||
      name === 'reg' && /^(?:delete|restore|import|load|unload)$/u.test(args[0] ?? '') ||
      name === 'takeown' && args.includes('/r') ||
      name === 'icacls' && args.includes('/t') && args.some(arg => /^\/(?:grant|deny|remove|reset|setowner|inheritance)\b/u.test(arg ?? '')) ||
      name === 'robocopy' && (args.includes('/mir') || args.includes('/purge')) ||
      name === 'ipconfig' && args.some(arg => /^\/(?:release|renew|flushdns|registerdns)/u.test(arg ?? ''))) {
    return confirm('修改系统状态或批量覆盖文件需要单次授权');
  }
  if (kind === 'powershell' && name === 'start-process' && args.includes('runas')) return confirm('提升系统权限需要单次授权');
  return undefined;
}

export function inspectNativeRisk(kind: Exclude<ShellKind, 'posix'>, syntax: NativeShellSyntax, depth = 0): Risk | undefined {
  let risk: Risk | undefined = syntax.uncertainty ? { action: 'unparsed', diagnostic: syntax.uncertainty } : undefined;
  for (const call of syntax.calls) {
    const words = call.words.map(word => word ?? undefined);
    const inner = kind === 'cmd' && words[0]?.toLowerCase() === 'call' ? inspectCall(words.slice(1), depth + 1) : undefined;
    const next = strongest(strongest(nativeSystemRisk(kind, words), inspectCall(words, depth)), inner);
    if (next) risk = strongest(risk, atLine(next, call.line));
    if (risk?.action === 'block') return risk;
  }
  for (const write of syntax.writes) {
    if (write.path && rawDevice(write.path)) return atLine(block('禁止向原始块设备重定向'), write.line);
    if (write.path === null) risk = strongest(risk, atLine(confirm('重定向目标无法核实'), write.line));
  }
  return risk;
}

function wordValue(word: Parameters<typeof readWord>[0], program = false): string | undefined {
  const single = word.parts.length === 1 ? word.parts[0] : undefined;
  if (single?.type === 'Lit' && /^(?:[a-z]:\\|\\\\)/iu.test(single.value)) return single.value;
  try {
    const argument = readWord(word);
    return program && argument.glob ? undefined : argument.value;
  }
  catch { return undefined }
}

function inspectTree(parsed: ParsedShell, depth: number): Risk | undefined {
  const { parser, tree } = parsed;
  const { RdrOut, AppOut, RdrInOut, ClbOut, RdrAll, AppAll, RdrAllClob, AppAllClob } = parser.RedirOperator;
  const writes = new Set<number>([RdrOut, AppOut, RdrInOut, ClbOut, RdrAll, AppAll, RdrAllClob, AppAllClob]);
  let risk: Risk | undefined;
  parser.walk(tree, {
    enter(node, parent) {
      if (node.type === 'CallExpr') {
        const next = inspectCall(node.args.map((word, index) => wordValue(word, index === 0)), depth);
        if (next) risk = strongest(risk, parent?.type === 'Stmt' ? atLine(next, parent.position.line) : next);
      }
      if (node.type === 'Redirect' && node.word && writes.has(node.op)) {
        const target = wordValue(node.word);
        if (target && rawDevice(target)) risk = atLine(block('禁止将命令输出写入原始块设备'), node.opPos.line);
      }
    },
    exit: () => risk?.action !== 'block',
  });
  return risk;
}

function inspectUnparsed(source: string, depth: number): Risk | undefined {
  // Native shell syntax may fail the POSIX parser. Check recognizable command groups before asking for confirmation.
  let words: (string | undefined)[] = [];
  let risk: Risk | undefined;
  for (const [token] of source.matchAll(/"[^"\r\n]*"|'[^'\r\n]*'|[;&|(){}\r\n]+|[^\s;&|(){}"']+/gu)) {
    if (/^[;&|(){}\r\n]+$/u.test(token)) {
      risk = strongest(risk, inspectCall(words, depth));
      if (risk?.action === 'block') return risk;
      words = [];
    } else {
      words.push(token.replace(/^(["'])(.*)\1$/u, '$2'));
    }
  }
  return strongest(risk, inspectCall(words, depth));
}

function inspectInline(source: string | undefined, depth: number): Risk | undefined {
  if (source === undefined || depth > 12) return confirm('无法核实内联 Shell 命令');
  return inspectShellCommand(source, depth).risk;
}

export function inspectShellCommand(source: string, depth = 0, shell?: string): Inspection {
  if (source.length > 128_000 || source.includes('\0')) return { risk: block('命令超出可检查的长度或包含空字符') };
  let parsed: ParsedShell;
  try { parsed = parseShell(source, shell) }
  catch (error) {
    // Keep the original risk checks even when a stricter dialect rejects the input.
    const fallback = shell && inspectShellCommand(source, depth).risk;
    if (fallback && fallback.action !== 'unparsed') return { risk: fallback };
    const pos = error instanceof Error && 'pos' in error ? error.pos : undefined;
    const line = pos && typeof pos === 'object' && 'line' in pos && typeof pos.line === 'number' ? pos.line : undefined;
    const diagnostic: CommandDiagnostic = { kind: 'syntax', ...(line !== undefined && { line }), message: '无法完整解析命令语法。' + errorText(error) };
    return { ...optionalField('risk', strongest(inspectUnparsed(source, depth), { action: 'unparsed', diagnostic })) };
  }
  if (!parsed.tree.stmts.length) return { risk: block('命令中没有可执行的语句') };
  const risk = inspectTree(parsed, depth);
  return { parsed, ...(risk !== undefined && { risk }) };
}
