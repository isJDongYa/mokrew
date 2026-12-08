import { createRequire } from 'node:module';
import { devNull, homedir } from 'node:os';
import { basename, delimiter, dirname, isAbsolute, join, resolve as resolvePath, sep } from 'node:path';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import { errorText } from '@mokrew/contracts/schema';
import { inside } from '@mokrew/contracts/tool';
import { checkedGit, checkReadCommand } from './read-commands.js';
import type { ShellArgument } from './read-commands.js';

type Parser = typeof import('sh-syntax/sync');
type Statement = ReturnType<Parser['parse']>['stmts'][number];
type Command = NonNullable<Statement['cmd']>;
type Word = Extract<Command, { type: 'CallExpr' }>['args'][number];
type Redirect = Statement['redirs'][number];
const require = createRequire(import.meta.url);
const quote = (value: string): string => "'" + value.replaceAll("'", "'\\''") + "'";
const windows = process.platform === 'win32';
const shellPath = (path: string): string => windows ? path.replaceAll('\\', '/') : path;

export function parseShell(source: string) {
  const parser = require('sh-syntax/sync') as Parser;
  return { parser, tree: parser.parse(source) };
}

export type ParsedShell = ReturnType<typeof parseShell>;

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

function locations(files: FileEnvironment, selectedShell?: string) {
  const gitRoots = windows ? [...new Set([process.env.ProgramFiles, process.env['ProgramFiles(x86)']]
    .filter((path): path is string => Boolean(path && isAbsolute(path))))].map(path => join(path, 'Git')) : [];
  const selectedBash = windows && selectedShell && /^bash\.exe$/iu.test(basename(selectedShell)) ? selectedShell : undefined;
  if (selectedBash) {
    const parent = dirname(dirname(selectedBash));
    gitRoots.unshift(basename(parent).toLowerCase() === 'usr' ? dirname(parent) : parent);
  }
  const windowsRoots = gitRoots.flatMap(root => [join(root, 'cmd'), join(root, 'usr', 'bin')]);
  const roots = windows ? windowsRoots : ['/usr/bin', '/bin', '/sbin', '/opt/homebrew/bin', '/usr/local/bin'];
  const path = executable(files, windows ? selectedBash ? [selectedBash] : gitRoots.map(root => join(root, 'bin', 'bash.exe')) : ['/bin/sh']);
  if (!path) throw new Error('运行端未找到可执行已检查命令的 Shell');
  return { path, roots };
}

export function readWord(word: Word): ShellArgument {
  let value = '';
  let script = '';
  let glob = false;
  let mayBeOption = false;
  for (const part of word.parts) {
    if (part.type === 'SglQuoted' && !part.dollar) {
      value += part.value;
      script += quote(part.value);
      continue;
    }
    if (part.type === 'DblQuoted' && !part.dollar) {
      let quoted = '';
      for (const inner of part.parts) {
        if (inner.type !== 'Lit') throw new Error('双引号中的动态展开需要授权');
        quoted += inner.value.replace(/\\([\\$"\x60\n])/gu, (_, char: string) => char === '\n' ? '' : char);
      }
      value += quoted;
      script += quote(quoted);
      continue;
    }
    if (part.type !== 'Lit') throw new Error('命令或参数包含需要授权的动态展开');
    let raw = part.value;
    if (!value && script === '' && raw.startsWith('~')) {
      if (raw !== '~' && !raw.startsWith('~/')) throw new Error('带用户名的主目录展开需要授权');
      const home = shellPath(homedir());
      value += home;
      script += quote(home);
      raw = raw.slice(1);
    }
    if (/\{[^{}]*(?:,|\.\.)[^{}]*\}/u.test(raw)) throw new Error('花括号展开需要授权');
    // Quote literal fragments separately so only the recognized pattern tokens can expand.
    for (const [token] of raw.matchAll(/\\[\s\S]|\[[!^]?[a-zA-Z0-9_.-]+\]|[*?]|[^\\*?[]+|./gsu)) {
      if (token.startsWith('\\')) {
        const char = token.slice(1);
        if (char && char !== '\n') { value += char; script += quote(char) }
      } else if (token === '*' || token === '?' || token.startsWith('[') && token.length > 1 && token.endsWith(']')) {
        if (value === '') mayBeOption = true;
        value += token;
        script += token;
        glob = true;
      } else {
        value += token;
        script += quote(token);
      }
    }
  }
  if (value.includes('\0')) throw new Error('参数包含空字符');
  return { value, script: script || "''", glob, mayBeOption };
}

export const gitFlags = ['--no-pager', '--no-optional-locks'];
export const gitDefaults = ['-c', 'core.fsmonitor=false', '-c', 'core.hooksPath=' + (windows ? 'NUL' : devNull),
  '-c', 'log.showSignature=false', '-c', 'submodule.recurse=false', '-c', 'maintenance.auto=false'];
const harmlessEnvironment = /^(?:LANG|LANGUAGE|LC_(?:ALL|COLLATE|CTYPE|MESSAGES|MONETARY|NUMERIC|TIME)|TZ)$/u;
const xargsValueOptions = new Set(['-n', '-s', '-P', '--max-args', '--max-chars', '--max-procs']);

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
  workspace?: string, selectedShell?: string): { launch: ShellLaunch } | { reason: string } {
  let line = 1;
  try {
    const { parser: { BinCmdOperator, RedirOperator }, tree: { stmts } } = parsed;
    if (!stmts.length) throw new Error('命令中没有可执行的语句');
    const { path: shell, roots } = locations(files, selectedShell);
    const env: NodeJS.ProcessEnv = {
      PATH: [...new Set([...(windows ? [dirname(shell)] : []), ...roots])].join(delimiter), HOME: homedir(),
      LANG: 'C', GIT_CONFIG_NOSYSTEM: '1', GIT_CONFIG_GLOBAL: devNull, GIT_NO_LAZY_FETCH: '1',
      GIT_ALLOW_PROTOCOL: '', GIT_OPTIONAL_LOCKS: '0', GIT_TERMINAL_PROMPT: '0',
    };
    if (windows) {
      env.SystemRoot = process.env.SystemRoot;
      env.MSYSTEM = 'MINGW64';
    }
    const repoChecks = new Map<string, { path: string; args: string[]; cwd: string; line: number }>();
    const resolved = new Map<string, string>();

    function resolveProgram(program: ShellArgument, name: string): string {
      let path = resolved.get(name);
      if (!path) {
        path = executable(files, roots.map(root => join(root, name + (windows ? '.exe' : '')))) ??
          (name === 'rg' ? programPaths(files, name).find(path => (!windows || path.toLowerCase().endsWith('.exe')) &&
            (!workspace || !inside(workspace, path))) : undefined);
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
      const defaults = verb!.value === 'config' ? [] : gitDefaults;
      const base = [quote(shellPath(path)), ...[...gitFlags, ...defaults].map(quote), ...global.map(arg => arg.script), verb!.script];
      const tail = verb!.value === 'stash'
        ? [operands[0]!.script, ...['--no-ext-diff', '--no-textconv'].map(quote), ...operands.slice(1).map(arg => arg.script)]
        : [...safeguards.map(quote), ...operands.map(arg => arg.script)];
      const argv = [...base, ...tail].join(' ');
      if (verb!.value === 'config') return '(unset GIT_CONFIG_GLOBAL GIT_CONFIG_NOSYSTEM\n' + argv + '\n)';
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
        const arg = args[offset]!;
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
      if (named && !externalOnly && name === 'cd') {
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
            if (files.statSync(destination).isDirectory()) success.push(physical ? files.realpathSync.native(destination) : destination);
          } catch (error) {
            const code = (error as NodeJS.ErrnoException).code;
            if (code !== 'ENOENT' && code !== 'ENOTDIR') throw error;
          }
        }
        return { code: ['cd', ...args.map(arg => arg.script)].join(' '), success: directories(success), failure: incoming };
      }
      if (named && !externalOnly && ['echo', 'test', '[', 'true', 'false', ':'].includes(name)) {
        return simple([name, ...args.map(arg => arg.script)].join(' '));
      }
      if (named && !externalOnly && name === 'command') {
        if ((values[0] === '-v' || values[0] === '-V') && args.slice(1).every(arg => !arg.glob && !arg.value.startsWith('-'))) {
          return simple(['command', ...args.map(arg => arg.script)].join(' '));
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
      const path = resolveProgram(program, name);
      if (name === 'git') return simple(git(path, args, incoming));
      if (name === 'xargs') return simple(quote(shellPath(path)) + ' ' + xargs(args));
      const fixed = name === 'awk' || name === 'gawk' ? [awkMode(path)] : [];
      return simple([quote(shellPath(path)), ...fixed, ...args.map(arg => arg.script)].join(' '));
    }

    function redirection(redir: Redirect): string {
      if (!redir.word || redir.n && !/^[012]$/u.test(redir.n.value)) throw new Error('文件描述符重定向需要授权');
      const fd = redir.n?.value ?? '';
      const arg = readWord(redir.word);
      if (arg.glob) throw new Error('重定向需要明确的路径或文件描述符');
      if (redir.op === RedirOperator.RdrIn) return fd + '<' + arg.script;
      if (redir.op === RedirOperator.DplIn && /^[0-2-]$/u.test(arg.value)) return fd + '<&' + arg.value;
      if (redir.op === RedirOperator.DplOut && /^[0-2-]$/u.test(arg.value)) return fd + '>&' + arg.value;
      if (arg.value === '/dev/null' && (redir.op === RedirOperator.RdrOut || redir.op === RedirOperator.AppOut)) {
        return fd + (redir.op === RedirOperator.AppOut ? '>>' : '>') + '/dev/null';
      }
      throw new Error('重定向到 ' + arg.value + ' 未确认为只读');
    }

    function fallback(paths: string[], incoming: string[]): string[] { return paths.length ? paths : incoming }
    function list(stmts: Statement[], incoming: string[]): Flow {
      const lines: string[] = [];
      let result: Flow = { code: ':', success: incoming, failure: [] };
      for (const stmt of stmts) {
        result = statement(stmt, directories(result.success, result.failure));
        lines.push(result.code);
      }
      return { ...result, code: lines.join('\n') || ':' };
    }

    function conditional(cmd: Extract<Command, { type: 'IfClause' }>, incoming: string[]): Flow {
      const condition = list(cmd.cond, incoming);
      const pass = list(cmd.then, fallback(condition.success, incoming));
      const next = fallback(condition.failure, incoming);
      const other = cmd.else && (cmd.else.cond.length ? conditional(cmd.else, next) : list(cmd.else.then, next));
      const otherwise = other ? (cmd.else!.cond.length ? '\nel' : '\nelse\n') + other.code : '';
      return {
        code: 'if\n' + condition.code + '\nthen\n' + pass.code + otherwise,
        success: directories(pass.success, other?.success ?? next),
        failure: directories(pass.failure, other?.failure ?? []),
      };
    }

    function statement(stmt: Statement, incoming: string[], mergeStderr = false): Flow {
      line = stmt.position.line;
      if (!stmt.cmd || stmt.background || stmt.coprocess || stmt.disown) throw new Error('后台或协进程命令需要授权');
      const redirects = stmt.redirs.map(redirection);
      const cmd = stmt.cmd;
      let result: Flow;
      switch (cmd.type) {
        case 'CallExpr': {
          const [program, ...args] = cmd.args.map(readWord);
          if (!program) throw new Error('没有可核对的命令，Shell 变量赋值需要授权');
          const assignments = cmd.assigns.map(({ name, value, index, append, array }) => {
            if (!name || !value || index || append || array) throw new Error('Shell 变量赋值需要授权');
            return envAssignment(name.value, readWord(value));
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
          const left = statement(cmd.x, incoming, cmd.op === BinCmdOperator.PipeAll);
          const right = statement(cmd.y, pipe ? incoming : fallback(and ? left.success : left.failure, incoming), mergeStderr);
          const code = left.code + (and ? ' && ' : or ? ' || ' : ' | ') + right.code;
          result = pipe ? { code, success: incoming, failure: incoming }
            : { code, success: directories(right.success, or ? left.success : []),
              failure: directories(right.failure, and ? left.failure : []) };
          mergeStderr = false;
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
      if (mergeStderr) redirects.push('2>&1');
      if (redirects.length) {
        result.code += ' ' + redirects.join(' ');
        result.failure = directories(result.failure, incoming);
      }
      if (stmt.negated) return { code: '! ' + result.code, success: result.failure, failure: result.success };
      return result;
    }

    const script = list(stmts, [cwd]).code;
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
    return { launch: { path: shell, args: windows ? ['--noprofile', '--norc', '-c', script] : ['-c', script], env } };
  } catch (error) {
    const position = error instanceof Error && 'pos' in error ? error.pos as { line?: number } | undefined : undefined;
    return { reason: '第 ' + (position?.line ?? line) + ' 行 ' + errorText(error) };
  }
}
