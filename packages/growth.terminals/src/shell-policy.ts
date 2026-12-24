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
import type { Command, Redirect, Stmt as Statement, Word } from 'sh-syntax/sync';
import { devNull, homedir } from 'node:os';
import { basename, delimiter, dirname, isAbsolute, join, resolve as resolvePath, sep } from 'node:path';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import type { CommandDiagnostic } from '@mokrew/contracts/schema';
import { inside } from '@mokrew/contracts/tool';
import { checkedGit, checkReadCommand } from './read-commands.js';
import type { ShellArgument } from './read-commands.js';
import { checkLoopData, conditionTest, hereDocument, readCondition } from './shell-control.js';
import { diagnostic, ShellIssue } from './shell-diagnostic.js';
import { quote, quotedVariable, readWord, shellPath, type ParsedShell } from './shell-syntax.js';
import { windowsGitRoots } from './windows-git.js';

const windows = process.platform === 'win32';

function executable(files: FileEnvironment, candidates: string[]): string | undefined {
  return candidates.find(path => {
    try {
      const info = files.statSync(path);
      return info.isFile() && (windows || Boolean(info.mode & 0o111));
    } catch { return false }
  });
}

function programPaths(files: FileEnvironment, program: string): string[] {
  const folders = (process.env.PATH ?? '').split(delimiter).filter(isAbsolute);
  const suffixes = windows && !/\.[a-z\d]+$/iu.test(program)
    ? (process.env.PATHEXT ?? '.EXE;.COM;.CMD;.BAT').split(';').filter(Boolean) : [''];
  return [...new Set(folders.flatMap(folder => suffixes.flatMap(suffix => {
    try {
      const path = files.realpathSync(join(folder, program + suffix));
      const info = files.statSync(path);
      return info.isFile() && (windows || Boolean(info.mode & 0o111)) ? [path] : [];
    } catch { return [] }
  })))];
}

export function systemRoots(env: ShellLaunch['env'], trusted: string[]): string[] {
  // Respect the selected environment's ordering only among the existing system roots.
  const preferred = (env.PATH ?? '').split(delimiter).filter(folder => trusted.includes(folder));
  return [...new Set([...preferred, ...trusted])];
}

function locations(files: FileEnvironment, { path, env }: ShellLaunch, workspace: string) {
  const gitRoots = windows ? windowsGitRoots() : [];
  const name = basename(path).toLowerCase().replace(/\.exe$/u, '');
  if (windows && name === 'bash') {
    const parent = dirname(dirname(path));
    gitRoots.unshift(basename(parent).toLowerCase() === 'usr' ? dirname(parent) : parent);
  }
  const windowsRoots = gitRoots.flatMap(root => [join(root, 'cmd'), join(root, 'usr', 'bin')]);
  const roots = windows ? windowsRoots : systemRoots(env, ['/usr/bin', '/bin', '/sbin', '/opt/homebrew/bin', '/usr/local/bin']);
  // Changing the shell changes built-ins, glob failures and even pipeline exit codes.
  if (!(windows ? name === 'bash' : ['sh', 'bash', 'dash', 'ash', 'zsh'].includes(name) && roots.includes(dirname(path))) ||
      !isAbsolute(path) || !executable(files, [path]) || inside(workspace, files.realpathSync(path))) {
    throw new Error('当前 Shell 不支持只读验证，需要授权使用 ' + path);
  }
  const flags = name === 'bash' ? ['--noprofile', '--norc'] : name === 'zsh' ? ['-f'] : [];
  return { name, flags, roots };
}

export const gitFlags = ['--no-pager', '--no-optional-locks'];
// Git for Windows rejects Node's device namespace path for the global config.
export const gitNullDevice = windows ? 'NUL' : devNull;
export const gitDefaults = ['-c', 'core.fsmonitor=false', '-c', 'core.hooksPath=' + gitNullDevice,
  '-c', 'log.showSignature=false', '-c', 'submodule.recurse=false', '-c', 'maintenance.auto=false'];
const harmlessEnvironment = /^(?:LANG|LANGUAGE|LC_(?:ALL|COLLATE|CTYPE|MESSAGES|MONETARY|NUMERIC|TIME)|TZ)$/u;
export function languageEnvironment(env: ShellLaunch['env']): NodeJS.ProcessEnv {
  return Object.fromEntries(Object.entries(env).filter(([name]) => harmlessEnvironment.test(name)));
}
const xargsValueOptions = new Set(['-n', '-s', '-P', '--max-args', '--max-chars', '--max-procs']);
const loopConsumers = new Set(['printf', 'echo', 'test', '[', 'cat', 'head', 'wc', 'ls', 'grep', 'rg', 'sort']);
const loopItem: ShellArgument = { value: '*', script: '"$__mokrew_item"', glob: true, mayBeOption: true };

interface Flow {
  code: string;
  success: string[];
  failure: string[];
}

function directories(...groups: string[][]): string[] {
  const result = [...new Set(groups.flat())];
  if (result.length > 32) throw new Error('无法核对复合命令中全部可能的工作目录');
  return result;
}

function envAssignment(name: string, value: ShellArgument): string {
  if (!harmlessEnvironment.test(name) || value.glob) throw new Error('环境变量 ' + name + ' 的设置需要授权');
  return name + '=' + quote(value.value);
}

export function checkShell(files: FileEnvironment, probe: ProcessEnvironment['probeCommand'], parsed: ParsedShell, cwd: string,
  workspace: string, selected: ShellLaunch): { launch: ShellLaunch } | { diagnostic: CommandDiagnostic } {
  let line = 1;
  try {
    const { parser: { BinCmdOperator, RedirOperator }, tree: { stmts } } = parsed;
    if (!stmts.length) throw new Error('命令中没有可执行的语句');
    const shell = selected.path;
    const { name: dialect, flags, roots } = locations(files, selected, workspace);
    if (parsed.source.includes('\r')) throw new Error('Shell 解析会改变回车字符，请使用 LF 换行或授权执行原命令');
    const env: NodeJS.ProcessEnv = {
      PATH: [...new Set([...(windows ? [dirname(shell)] : []), ...roots])].join(delimiter), HOME: homedir(),
      ...languageEnvironment(selected.env), GIT_CONFIG_NOSYSTEM: '1', GIT_CONFIG_GLOBAL: gitNullDevice, GIT_NO_LAZY_FETCH: '1',
      GIT_ALLOW_PROTOCOL: '', GIT_OPTIONAL_LOCKS: '0', GIT_TERMINAL_PROMPT: '0',
    };
    if (windows) {
      env.SystemRoot = process.env.SystemRoot;
      env.MSYSTEM = 'MINGW64';
    }
    const repoChecks = new Map<string, { path: string; args: string[]; cwd: string; line: number }>();
    const resolved = new Map<string, string>();
    const variables = new Map<string, string>();
    let loopName: string | undefined;
    let remaining = 256_000;
    const read = (word: Word): ShellArgument => {
      const arg = readWord(word, variables, dialect);
      remaining -= arg.script.length;
      if (remaining < 0) throw new Error('变量展开后命令过长，请拆分命令');
      return arg;
    };
    const dataWord = (word: Word): ShellArgument => {
      // A loop value is one quoted data argument. Treat its contents as unknown,
      // including the possibility of a leading dash. Never use it as program text.
      if (loopName && quotedVariable(word, loopName)) return loopItem;
      return read(word);
    };
    function localName(name?: string): string {
      if (!name || !/^[a-z][a-zA-Z0-9_]*$/u.test(name) || Object.hasOwn(selected.env, name) ||
          /^(?:path|status|pipestatus|options|commands|functions|aliases|fpath|cdpath|manpath|argv|match|signals|history|reply)$/u.test(name)) {
        throw new ShellIssue('dynamic', '需要明确的普通局部变量名，环境变量和 Shell 特殊变量需要授权');
      }
      return name;
    }

    function resolveProgram(program: ShellArgument, name: string): string {
      let path = resolved.get(name);
      if (!path) {
        path = executable(files, roots.map(root => join(root, name + (windows ? '.exe' : '')))) ??
          (name === 'rg' ? programPaths(files, name).find(path => (!windows || path.toLowerCase().endsWith('.exe')) &&
            !inside(workspace, path)) : undefined);
        if (!path) throw new Error('未找到用于只读执行的系统程序 ' + name);
        resolved.set(name, path);
      }
      if (program.value !== basename(program.value) && (!isAbsolute(program.value) ||
        files.realpathSync(program.value) !== files.realpathSync(path))) {
        throw new Error('程序路径未确认为系统程序 ' + program.value);
      }
      return path;
    }

    function programName(program: ShellArgument): string {
      if (program.glob) throw new Error('需要明确的可执行程序');
      const base = basename(program.value);
      return windows ? base.replace(/\.exe$/iu, '').toLowerCase() : base;
    }

    function git(path: string, args: ShellArgument[], workingDirectories: string[]): string {
      const { global, invocation, safeguards, worktree } = checkedGit(args);
      const [verb, ...operands] = invocation;
      const defaults = verb.value === 'config' ? [] : gitDefaults;
      const base = [quote(shellPath(path)), ...[...gitFlags, ...defaults].map(quote), ...global.map(arg => arg.script), verb.script];
      const tail = verb.value === 'stash'
        ? [itemAt(operands, 0).script, ...['--no-ext-diff', '--no-textconv'].map(quote), ...operands.slice(1).map(arg => arg.script)]
        : [...safeguards.map(quote), ...operands.map(arg => arg.script)];
      const argv = [...base, ...tail].join(' ');
      if (verb.value === 'config') return '(unset GIT_CONFIG_GLOBAL GIT_CONFIG_NOSYSTEM\n' + argv + '\n)';
      if (worktree) {
        const configArgs = [...gitFlags, ...gitDefaults, ...global.map(arg => arg.value),
          'config', '--includes', '--get-regexp', '^filter\\..*\\.(clean|process)$'];
        // Git Bash must apply the same argument and environment conversion to the probe and the query.
        const probePath = windows ? shell : path;
        const args = windows ? ['--noprofile', '--norc', '-c',
          'exec ' + [shellPath(path), ...configArgs].map(quote).join(' ')] : configArgs;
        for (const cwd of workingDirectories) {
          const key = JSON.stringify([probePath, args, cwd]);
          if (!repoChecks.has(key)) repoChecks.set(key, { path: probePath, args, cwd, line });
        }
      }
      return argv;
    }

    function awkMode(path: string): string {
      const real = files.realpathSync(path);
      if (process.platform === 'darwin' && real === '/usr/bin/awk') return '-safe';
      if (/^gawk(?:\.exe)?$/iu.test(basename(real))) return '--sandbox';
      throw new Error('当前 awk 未提供受支持的只读执行模式');
    }

    function xargs(args: ShellArgument[]): string {
      let offset = 0;
      while (offset < args.length) {
        const arg = itemAt(args, offset);
        if (arg.glob) throw new Error('xargs 需要明确的选项和子命令');
        if (arg.value === '--') { offset += 1; break }
        if (!arg.value.startsWith('-')) break;
        if (['--null', '--no-run-if-empty', '--verbose'].includes(arg.value) ||
            /^(?:-[0rt]+|-[0rt]*[nsP]\d+|--max-(?:args|chars|procs)=\d+)$/u.test(arg.value)) { offset += 1; continue }
        if ((xargsValueOptions.has(arg.value) || /^-[0rt]+[nsP]$/u.test(arg.value)) &&
            !args[offset + 1]?.glob && /^\d+$/u.test(args[offset + 1]?.value ?? '')) {
          offset += 2;
          continue;
        }
        throw new Error('xargs 选项 ' + arg.value + ' 未确认为只读用法');
      }
      const [target, ...argv] = args.slice(offset);
      if (!target) throw new Error('xargs 需要明确的子命令');
      const name = programName(target);
      const allArgumentsReadOnly = ['wc', 'cat', 'head', 'ls', 'grep'].includes(name);
      if (!allArgumentsReadOnly && !['rg', 'sort', 'stat', 'file', 'du', 'df', 'sha256sum'].includes(name)) {
        throw new Error('xargs 的子命令 ' + name + ' 未确认为只读');
      }
      if (argv.some(arg => arg.glob)) throw new Error('xargs 子命令需要明确的固定参数');
      const checked = checkReadCommand(name, argv);
      if (!allArgumentsReadOnly && !(checked?.end && argv.at(-1)?.value === '--')) {
        throw new Error('xargs 需要用 -- 隔开子命令的固定选项与追加参数');
      }
      return [...args.slice(0, offset).map(arg => arg.script), quote(shellPath(resolveProgram(target, name))),
        ...argv.map(arg => arg.script)].join(' ');
    }

    const literal = (value: string): ShellArgument => ({ value, script: quote(value), glob: false, mayBeOption: false });

    function call(program: ShellArgument, args: ShellArgument[], incoming: string[], externalOnly = false): Flow {
      const name = programName(program);
      const named = program.value === basename(program.value);
      const values = args.map(arg => arg.value);
      const simple = (code: string): Flow => ({ code, success: incoming, failure: incoming });
      // A lookup must describe the target PATH. Keep it in a subshell, isolated
      // from the system-only PATH used for every executable and Git preflight.
      const lookup = (head: string): Flow => {
        const code = [head, ...args.map(arg => arg.script)].join(' ');
        if (windows || selected.env.PATH === undefined || selected.env.PATH === env.PATH) return simple(code);
        const path = quote(selected.env.PATH);
        remaining -= path.length;
        if (remaining < 0) throw new Error('命令路径查询过多，请拆分命令');
        return simple('(\nPATH=' + path + '\n' + code + '\n)');
      };
      if (named && !externalOnly && name === 'cd') {
        if (loopName) throw new Error('无法核实循环中每次切换后的工作目录');
        let offset = 0;
        let physical = false;
        while (values[offset] === '-P' || values[offset] === '-L') {
          physical = values[offset] === '-P';
          offset += 1;
        }
        const end = values[offset] === '--';
        const paths = args.slice(offset + Number(end));
        if (paths.length > 1 || paths[0]?.glob || paths[0]?.value === '-' ||
            !end && paths[0]?.value.startsWith('-')) {
          throw new Error('cd 需要明确的目录');
        }
        const target = paths[0]?.value ?? homedir();
        const targetPath = windows ? target.replace(/^\/([A-Za-z])(?=\/|$)/u, '$1:') : target;
        if (windows && (targetPath.includes('\\') || targetPath.startsWith('/') || /^[a-z]:(?!\/)/iu.test(targetPath))) {
          throw new Error('cd 的目录无法映射到 Git Bash 的工作目录');
        }
        const success: string[] = [];
        for (const current of incoming) {
          const destination = physical ? (isAbsolute(targetPath) ? targetPath : current + sep + targetPath)
            : resolvePath(current, targetPath);
          try {
            if (files.statSync(destination).isDirectory()) success.push(physical ? files.realpathSync(destination) : destination);
          } catch (error) {
            const code = error instanceof Error && 'code' in error ? error.code : undefined;
            if (code !== 'ENOENT' && code !== 'ENOTDIR') throw error;
          }
        }
        return { code: ['cd', ...args.map(arg => arg.script)].join(' '), success: directories(success), failure: incoming };
      }
      if (named && !externalOnly && ['echo', 'test', '[', 'true', 'false', ':'].includes(name)) {
        return simple([name, ...args.map(arg => arg.script)].join(' '));
      }
      if (named && !externalOnly && (name === 'printf' || name === 'pwd')) {
        checkReadCommand(name, args);
        if (name === 'printf') {
          const format = args[values[0] === '--' ? 1 : 0];
          if (values[0]?.startsWith('-') && values[0] !== '--' || format?.glob || /%[-+ 0#\d.*$]*n/u.test(format?.value ?? '')) {
            throw new Error('printf 需要明确的只读输出格式');
          }
        }
        return simple([name, ...args.map(arg => arg.script)].join(' '));
      }
      if (named && !externalOnly && name === 'command') {
        if ((values[0] === '-v' || values[0] === '-V') && args.slice(1).every(arg => !arg.glob && !arg.value.startsWith('-'))) {
          return lookup('command');
        }
        const [inner, ...innerArgs] = args[0]?.value === '--' ? args.slice(1) : args;
        if (!inner || inner.value.startsWith('-') || programName(inner) === 'command') {
          throw new Error('command 需要明确的子命令');
        }
        return call(inner, innerArgs, incoming);
      }
      if (named && !externalOnly && name === 'env') {
        const assignments: string[] = [];
        let offset = 0;
        for (const arg of args) {
          const equal = arg.value.indexOf('=');
          if (equal < 1) break;
          if (arg.glob) throw new Error('env 需要明确的环境变量值');
          assignments.push(envAssignment(arg.value.slice(0, equal), literal(arg.value.slice(equal + 1))));
          offset += 1;
        }
        const [inner, ...innerArgs] = args.slice(offset);
        if (!inner || inner.value.startsWith('-')) throw new Error('env 需要明确的子命令');
        const executable = call(inner, innerArgs, incoming, true);
        // The assignments are local to env's child, even for a generated subshell.
        return assignments.length
          ? simple('(\nexport ' + assignments.join(' ') + '\n' + executable.code + '\n)')
          : executable;
      }
      if (name !== 'git' && name !== 'xargs') checkReadCommand(name, args);
      if (named && name === 'which' && dialect === 'zsh' && !externalOnly) return lookup('builtin which');
      const path = resolveProgram(program, name);
      if (name === 'which') return lookup(quote(shellPath(path)));
      if (name === 'git') return simple(git(path, args, incoming));
      if (name === 'xargs') return simple(quote(shellPath(path)) + ' ' + xargs(args));
      const fixed = name === 'awk' || name === 'gawk' ? [awkMode(path)] : [];
      return simple([quote(shellPath(path)), ...fixed, ...args.map(arg => arg.script)].join(' '));
    }

    function redirection(redir: Redirect, bodies: string[]): string {
      line = redir.opPos.line;
      if (!redir.word || redir.n && !/^[012]$/u.test(redir.n.value)) throw new Error('文件描述符重定向需要授权');
      const fd = redir.n?.value ?? '';
      if (redir.op === RedirOperator.Hdoc || redir.op === RedirOperator.DashHdoc) {
        return fd + hereDocument(redir, redir.op === RedirOperator.DashHdoc, bodies);
      }
      const arg = read(redir.word);
      if (arg.glob) throw new Error('重定向需要明确的路径或文件描述符');
      if (redir.op === RedirOperator.WordHdoc) return fd + '<<<' + arg.script;
      if (redir.op === RedirOperator.RdrIn) return fd + '<' + arg.script;
      if (redir.op === RedirOperator.DplIn && /^[0-2-]$/u.test(arg.value)) return fd + '<&' + arg.value;
      if (redir.op === RedirOperator.DplOut && /^[0-2-]$/u.test(arg.value)) return fd + '>&' + arg.value;
      if (arg.value === '/dev/null' && (redir.op === RedirOperator.RdrOut || redir.op === RedirOperator.AppOut)) {
        return fd + (redir.op === RedirOperator.AppOut ? '>>' : '>') + '/dev/null';
      }
      if (redir.op === RedirOperator.DplIn) throw new Error('输入文件描述符需要授权');
      throw new ShellIssue('write', '重定向到 ' + arg.value + ' 可能写入文件');
    }

    function fallback(paths: string[], incoming: string[]): string[] { return paths.length ? paths : incoming }
    function list(stmts: Statement[], incoming: string[], topLevel = false): Flow {
      const lines: string[] = [];
      let result: Flow = { code: ':', success: incoming, failure: [] };
      for (const stmt of stmts) {
        result = statement(stmt, directories(result.success, result.failure), false, topLevel);
        lines.push(result.code);
      }
      return { ...result, code: lines.join('\n') || ':' };
    }

    function conditional(cmd: Extract<Command, { type: 'IfClause' }>, incoming: string[]): Flow {
      const condition = list(cmd.cond, incoming);
      const pass = list(cmd.then, fallback(condition.success, incoming));
      const next = fallback(condition.failure, incoming);
      const other = cmd.else && (cmd.else.cond.length ? conditional(cmd.else, next) : list(cmd.else.then, next));
      const otherwise = other && cmd.else ? (cmd.else.cond.length ? '\nel' : '\nelse\n') + other.code : '';
      return {
        code: 'if\n' + condition.code + '\nthen\n' + pass.code + otherwise,
        success: directories(pass.success, other?.success ?? next),
        failure: directories(pass.failure, other?.failure ?? []),
      };
    }

    function loop(variable: string | undefined, header: string, body: Statement[], incoming: string[]): Flow {
      const name = localName(variable);
      if (loopName || variables.has(name)) throw new Error('嵌套循环或覆盖已有变量需要授权');
      loopName = name;
      const contents = list(body, incoming);
      loopName = undefined;
      return { code: header + '\ndo\n' + contents.code + '\ndone', success: incoming, failure: incoming };
    }

    function statement(stmt: Statement, incoming: string[], piped = false, topLevel = false): Flow {
      line = stmt.position.line;
      if (!stmt.cmd || stmt.background || stmt.coprocess || stmt.disown) throw new Error('后台或协进程命令需要授权');
      const bodies: string[] = [];
      const redirects = stmt.redirs.map(redir => redirection(redir, bodies));
      line = stmt.position.line;
      const cmd = stmt.cmd;
      let result: Flow;
      switch (cmd.type) {
        case 'CallExpr': {
          if (!cmd.args.length) {
            // Only unconditional top-level bindings can be substituted into later words.
            if (!topLevel || stmt.negated || redirects.length || !cmd.assigns.length) {
              throw new ShellIssue('dynamic', '条件或复合语句中的变量赋值需要授权');
            }
            for (const assignment of cmd.assigns) {
              const name = localName(assignment.name?.value);
              const arg = assignment.value ? read(assignment.value) : literal('');
              if (assignment.index || assignment.append || assignment.array || arg.glob || arg.value.length > 4096) {
                throw new ShellIssue('dynamic', '只接受静态字符串变量赋值');
              }
              variables.set(name, arg.value);
            }
            result = { code: ':', success: incoming, failure: [] };
            break;
          }
          const program = readWord(itemAt(cmd.args, 0));
          const args = cmd.args.slice(1).map(loopName && loopConsumers.has(program.value) ? dataWord : read);
          checkLoopData(program.value, args, loopItem);
          const assignments = cmd.assigns.map(({ name, value, index, append, array }) => {
            if (!name || !value || index || append || array) throw new Error('Shell 变量赋值需要授权');
            return envAssignment(name.value, read(value));
          });
          result = call(program, args, incoming);
          if (assignments.length) {
            const prefix = assignments.join(' ');
            result.code = result.code.startsWith('(')
              ? '(\nexport ' + prefix + '\n' + result.code + '\n)'
              : prefix + ' ' + result.code;
          }
          break;
        }
        case 'BinaryCmd': {
          const and = cmd.op === BinCmdOperator.AndStmt;
          const or = cmd.op === BinCmdOperator.OrStmt;
          const pipe = cmd.op === BinCmdOperator.Pipe || cmd.op === BinCmdOperator.PipeAll;
          if (!cmd.x || !cmd.y || !and && !or && !pipe) throw new Error('无法确认复合命令的连接方式');
          const left = statement(cmd.x, incoming, piped);
          const right = statement(cmd.y, pipe ? incoming : fallback(and ? left.success : left.failure, incoming), pipe);
          const code = left.code + (and ? ' && ' : or ? ' || ' : cmd.op === BinCmdOperator.PipeAll ? ' |& ' : ' | ') + right.code;
          result = pipe ? dialect === 'zsh' ? { ...right, code } : { code, success: incoming, failure: incoming }
            : { code, success: directories(right.success, or ? left.success : []),
              failure: directories(right.failure, and ? left.failure : []) };
          break;
        }
        case 'TestClause':
          result = { code: conditionTest(parsed.parser, cmd.x, dataWord), success: incoming, failure: incoming };
          break;
        case 'ForClause': {
          const iter = cmd.loop;
          if (cmd.select || cmd.braces || iter?.type !== 'WordIter' || iter.names.length || !iter.items.length) {
            throw new Error('只读 for 循环需要明确的迭代列表');
          }
          const items = iter.items.map(read);
          result = loop(iter.name?.value, 'for __mokrew_item in ' + items.map(item => item.script).join(' '), cmd.do, incoming);
          break;
        }
        case 'WhileClause': {
          const { name, prefix } = readCondition(cmd);
          if (!piped && !redirects.some(redir => /^(?:0)?</u.test(redir))) {
            throw new Error('只读 while 循环需要管道或明确的输入重定向');
          }
          result = loop(name, prefix + '__mokrew_item', cmd.do, incoming);
          break;
        }
        case 'Block': {
          result = list(cmd.stmts, incoming);
          result.code = '{\n' + result.code + '\n}';
          break;
        }
        case 'Subshell':
          result = { code: '(\n' + list(cmd.stmts, incoming).code + '\n)', success: incoming, failure: incoming };
          break;
        case 'IfClause':
          result = conditional(cmd, incoming);
          result.code += '\nfi';
          break;
        default: throw new Error('该 Shell 结构需要授权（' + cmd.type + '）');
      }
      if (redirects.length) {
        result.code += ' ' + redirects.join(' ');
        if (bodies.length) result.code = '{\n' + result.code + '\n' + bodies.join('\n') + '\n}';
        result.failure = directories(result.failure, incoming);
      }
      if (stmt.negated) return { code: '! ' + result.code, success: result.failure, failure: result.success };
      return result;
    }

    const script = list(stmts, [cwd], true).code;
    // These fixed, read-only Git probes finish before any part of the requested command is launched.
    const deadline = Date.now() + 2000;
    for (const check of repoChecks.values()) {
      line = check.line;
      const timeout = deadline - Date.now();
      if (timeout <= 0) throw new Error('Git 工作区配置检查超时');
      const status = probe(check.path, check.args, check.cwd, env, timeout);
      if (status === 0) throw new Error('Git 工作区配置了外部过滤器，需要授权执行');
      if (status !== 1) throw new Error('无法核对 Git 工作区配置');
    }
    return { launch: { path: shell, args: [...flags, '-c', script], env } };
  } catch (error) {
    return { diagnostic: diagnostic(error, line) };
  }
}
