import { createHash } from 'node:crypto';
import { devNull, hostname, release, userInfo } from 'node:os';
import { delimiter, isAbsolute, join, relative, resolve } from 'node:path';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { fileKind } from '@mokrew/contracts/file-format';
import { decoded } from '@mokrew/contracts/file-text';
import type { ToolResult } from '@mokrew/contracts/schema';
import { errorText, optionalString } from '@mokrew/contracts/schema';
import { tool } from '@mokrew/contracts/tool';
import type { ToolContext } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';

const gitQueries = ['git-version', 'git-root', 'git-branch', 'git-head', 'git-log', 'git-status',
  'git-staged', 'git-unstaged', 'git-untracked', 'git-files'] as const;
const textQueries = ['cat', 'head', 'tail', 'wc'] as const;
const pathQueries = ['ls', 'stat', 'find', 'grep', 'sha256', ...textQueries] as const;
const queries = ['pwd', ...pathQueries, 'which', 'whoami', 'date', 'runtime', ...gitQueries] as const;
const commands = {
  'git-version': ['--version'],
  'git-root': ['rev-parse', '--show-toplevel'],
  'git-branch': ['symbolic-ref', '--quiet', '--short', 'HEAD'],
  'git-head': ['rev-parse', '--verify', 'HEAD'],
  'git-log': ['log', '-15', '--no-show-signature', '--no-decorate', '--no-notes', '--no-patch', '--format=%h %s'],
  'git-staged': ['diff', '--cached', '--name-status', '--no-ext-diff', '--no-textconv', '--no-renames', '--ignore-submodules=all'],
  'git-unstaged': ['diff-files', '--name-status', '--no-ext-diff', '--no-textconv', '--no-renames', '--ignore-submodules=all'],
  'git-untracked': ['ls-files', '--others', '--exclude-standard'],
  'git-files': ['ls-files', '--cached'],
};
const ok = (text: string, value: unknown = text): ToolResult => ({ ok: true, text, value });
const maxTextBytes = 4 * 1024 * 1024;

function readText(files: FileEnvironment, path: string): string {
  const info = files.statSync(path);
  if (!info.isFile() || info.size > maxTextBytes) throw new Error('请指定不超过 4 MiB 的普通文本文件。');
  const bytes = files.readFileSync(path);
  if (fileKind(path, bytes.subarray(0, 8192)).kind !== 'text') throw new Error('此格式不能作为文本查询。');
  return decoded(bytes).text;
}

function programPaths(files: FileEnvironment, program: string): string[] {
  const folders = (process.env.PATH ?? '').split(delimiter).filter(isAbsolute);
  const suffixes = process.platform === 'win32' && !/\.[a-z\d]+$/iu.test(program) ? ['.exe', '.com', '.cmd', '.bat'] : [''];
  return [...new Set(folders.flatMap(folder => suffixes.flatMap(suffix => {
    try {
      const path = files.realpathSync(join(folder, program + suffix));
      const info = files.statSync(path);
      return info.isFile() && (process.platform === 'win32' || Boolean(info.mode & 0o111)) ? [path] : [];
    } catch { return [] }
  })))].slice(0, 30);
}

function search(files: FileEnvironment, root: string, kind: 'find' | 'grep', pattern: string, limit: number,
  checkPath: (path: string) => string, signal: AbortSignal): ToolResult {
  const queued = [root];
  const hits: { path: string; line?: number; text?: string }[] = [];
  let visited = 0;
  let textBytes = 0;
  const budget = 16 * 1024 * 1024;
  let bounded = false;
  for (let index = 0; index < queued.length && hits.length < limit; index++) {
    signal.throwIfAborted();
    const path = queued[index]!;
    try {
      if (checkPath(path) !== path) continue;
      const info = files.statSync(path);
      visited++;
      if (kind === 'find' && (relative(root, path) || path).includes(pattern)) hits.push({ path });
      if (info.isDirectory()) {
        const entries = files.readdirSync(path, { withFileTypes: true });
        for (const entry of entries) {
          if ((!entry.isFile() && !entry.isDirectory()) || entry.name === '.git') continue;
          if (queued.length >= 10_000) { bounded = true; break }
          queued.push(join(path, entry.name));
        }
      } else if (kind === 'grep' && info.isFile() && info.size <= maxTextBytes) {
        if (textBytes + info.size > budget) { bounded = true; break }
        textBytes += info.size;
        const lines = readText(files, path).split(/\r\n|[\r\n]/u);
        for (const [line, text] of lines.entries()) {
          if (text.includes(pattern)) hits.push({ path, line: line + 1, text: text.slice(0, 400) });
          if (hits.length >= limit) { bounded = true; break }
        }
      }
    } catch (error) { if (path === root) throw error }
  }
  const truncated = bounded || hits.length >= limit;
  const rows = hits.map(hit => hit.line === undefined ? hit.path : hit.path + ':' + hit.line + ' ' + hit.text);
  if (truncated) rows.push('已到查询范围或结果上限，可缩小路径范围继续。');
  return ok(rows.join('\n'), { hits, visited, truncated });
}

async function git(files: FileEnvironment, processes: ProcessEnvironment, tools: Pick<ToolKit, 'capture'>,
  query: keyof typeof commands, cwd: string, context: ToolContext): Promise<ToolResult & { count: number; preview: string }> {
  const installed = process.platform === 'win32'
    ? [process.env.ProgramFiles, process.env['ProgramFiles(x86)']].filter(Boolean).map(root => join(root!, 'Git', 'cmd', 'git.exe'))
    : process.platform === 'darwin' ? ['/usr/bin/git', '/opt/homebrew/bin/git', '/usr/local/bin/git'] : ['/usr/bin/git', '/bin/git', '/usr/local/bin/git'];
  const executable = installed.find(candidate => files.existsSync(candidate));
  if (!executable) throw new Error('未找到系统 Git。');
  const env: NodeJS.ProcessEnv = {
    LC_ALL: 'C', GIT_CONFIG_NOSYSTEM: '1', GIT_CONFIG_GLOBAL: devNull,
    GIT_TERMINAL_PROMPT: '0', GIT_NO_LAZY_FETCH: '1', GIT_OPTIONAL_LOCKS: '0', GIT_ALLOW_PROTOCOL: '',
  };
  if (process.platform === 'win32') env.SystemRoot = process.env.SystemRoot;
  const args = commands[query];
  const { signal } = context;
  const deadline = AbortSignal.timeout(8_000);
  return new Promise((resolveResult, reject) => {
    const child = processes.spawn(executable, ['--no-pager', '--no-optional-locks', '-c', 'core.fsmonitor=false', ...args], {
      cwd, env, stdio: ['ignore', 'pipe', 'pipe'], windowsHide: true, signal: AbortSignal.any([signal, deadline]),
    });
    const output = tools.capture(context, query + '.txt');
    const diagnostics = tools.capture(context, query + '-stderr.txt');
    let lines = 0;
    let last: number | undefined;
    let failure: unknown;
    let writeFailed = false;
    for (const [stream, capture] of [[child.stdout, output], [child.stderr, diagnostics]] as const) {
      stream.on('data', (chunk: Buffer) => {
        if (writeFailed) return;
        try {
          capture.write(chunk);
          if (capture === output && chunk.length) {
            for (const byte of chunk) if (byte === 10) lines++;
            last = chunk.at(-1);
          }
        } catch (error) {
          writeFailed = true;
          failure = error;
          child.kill();
        }
      });
    }
    child.once('error', error => { failure ??= error });
    child.once('close', code => {
      try {
        signal.throwIfAborted();
        if (writeFailed) throw failure;
        const stdout = output.finish();
        const stderr = diagnostics.finish();
        const count = lines + (last !== undefined && last !== 10 ? 1 : 0);
        const detached = code === 1 && query === 'git-branch' && !stderr.bytes;
        const success = !failure && !deadline.aborted && (code === 0 || detached);
        const lastLine = stdout.text.lastIndexOf('\n');
        const preview = (stdout.resource && lastLine >= 0 ? stdout.text.slice(0, lastLine + 1) : stdout.text).trim();
        const outputFiles = [stdout, stderr].flatMap(capture => capture.resource ? [{
          name: capture.resource.name, resource: capture.resource.id, bytes: capture.bytes, preview: capture.text,
        }] : []);
        const summary = success ? (detached ? 'HEAD 处于分离状态。' : preview)
          : [deadline.aborted ? 'Git 查询超时。' : failure ? errorText(failure) : 'Git 查询失败。', stderr.text.trim(), preview].filter(Boolean).join('\n');
        const refs = outputFiles.map(file => file.name + ' 使用 file_read 读取资源 ' + file.resource);
        resolveResult({ ok: success, failure: success ? undefined : deadline.aborted ? 'timed-out' : 'failed',
          text: [summary, ...refs].filter(Boolean).join('\n'), value: detached ? null : preview, count, preview,
          ...(outputFiles.length ? { outputFiles, resources: outputFiles.map(file => file.resource) } : {}) });
      } catch (error) {
        output.discard();
        diagnostics.discard();
        reject(error);
      }
    });
  });
}

export function installQueries(tools: Pick<ToolKit, 'path' | 'plan' | 'register' | 'capture'>,
  files: FileEnvironment, processes: ProcessEnvironment, workspace: (id: string) => string | undefined): void {
  tools.register(tool('terminal_query', '运行内置只读查询。pwd、ls、stat、find（路径字面搜索）、grep（文本字面搜索）、cat、head、tail、wc、sha256 查询目录和文件。which、whoami、date、runtime 查询运行环境。git-status 汇总已暂存、未暂存和未跟踪文件，也可查询 Git 版本、仓库根目录、分支、HEAD、日志和已跟踪文件。', {
    query: { type: 'string', enum: queries }, cwd: { type: 'string' }, path: { type: 'string' },
    pattern: { type: 'string', description: 'find 或 grep 使用的字面文本。' },
    limit: { type: 'integer', minimum: 1, maximum: 500, description: '目录项、匹配项或文本行上限。' },
    program: { type: 'string', description: 'which 只查询此程序名的位置。' },
  }, ['query'], (args, context) => {
    if (Object.keys(args).some(key => !['query', 'cwd', 'path', 'pattern', 'limit', 'program'].includes(key))) throw new Error('只读查询包含未知参数。');
    const query = queries.find(item => item === args.query);
    if (!query) throw new Error('未知只读查询。');
    const path = optionalString(args.path, '查询路径');
    if (path && !pathQueries.some(item => item === query)) throw new Error('此查询不接受文件路径。');
    const pattern = optionalString(args.pattern, '查找文字');
    if ((query === 'find' || query === 'grep') && (!pattern || pattern.length > 1024)) throw new Error('请输入查找文字，最多 1024 字符。');
    const program = optionalString(args.program, '程序名');
    if (query === 'which' && (!program || !/^[a-z\d_][a-z\d_.+-]{0,79}$/iu.test(program))) throw new Error('请输入单个程序名。');
    const limit = args.limit ?? (query === 'head' || query === 'tail' ? 10 : 100);
    if (typeof limit !== 'number' || !Number.isInteger(limit) || limit < 1 || limit > 500) throw new Error('查询上限需在 1 至 500 之间。');
    const cwdInput = args.cwd ?? (context.session.workspaceId ? workspace(context.session.workspaceId) : undefined);
    return tools.plan(context, true, async () => {
      if (query === 'runtime') {
        const value = { platform: process.platform, arch: process.arch, release: release(), hostname: hostname(),
          node: process.versions.node, electron: process.versions.electron };
        return ok(JSON.stringify(value), value);
      }
      if (query === 'date') return ok(new Date().toISOString());
      if (query === 'whoami') return ok(userInfo().username);
      if (query === 'which') {
        const paths = programPaths(files, program!);
        return ok(paths.join('\n') || '在运行端 PATH 中找不到 ' + program, paths);
      }
      const cwd = tools.path(context, cwdInput);
      if (!files.statSync(cwd).isDirectory()) throw new Error('工作目录不可用。');
      if (query === 'pwd') return ok(cwd);
      const target = path ? tools.path(context, resolve(cwd, path)) : cwd;
      if (query === 'ls') {
        const entries = files.readdirSync(target, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name));
        const items = entries.slice(0, limit).map(entry => ({
          name: entry.name, kind: entry.isDirectory() ? 'directory' : entry.isFile() ? 'file' : entry.isSymbolicLink() ? 'link' : 'other',
        }));
        return ok(items.map(item => item.kind + ' ' + item.name).join('\n') + (entries.length > items.length ? '\n仅显示前 ' + limit + ' 条。' : ''),
          { directory: target, items, total: entries.length });
      }
      if (query === 'stat') {
        const info = files.statSync(target);
        const value = { path: target, kind: info.isDirectory() ? 'directory' : info.isFile() ? 'file' : 'other',
          size: info.size, modifiedAt: info.mtime.toISOString() };
        return ok(JSON.stringify(value), value);
      }
      if (query === 'find' || query === 'grep') {
        return search(files, target, query, pattern!, limit, path => tools.path(context, path), context.signal);
      }
      if (query === 'sha256') {
        if (!files.statSync(target).isFile()) throw new Error('请选择普通文件。');
        const hash = createHash('sha256');
        for await (const chunk of files.createReadStream(target, { signal: context.signal })) hash.update(chunk as Buffer);
        return ok(hash.digest('hex'));
      }
      if (query === 'cat' || query === 'head' || query === 'tail' || query === 'wc') {
        const text = readText(files, target);
        const lines = text ? text.replace(/(?:\r\n|[\r\n])$/u, '').split(/\r\n|[\r\n]/u) : [];
        if (query === 'wc') {
          const value = { lines: lines.length, words: text.trim() ? text.trim().split(/\s+/u).length : 0,
            bytes: files.statSync(target).size };
          return ok(JSON.stringify(value), value);
        }
        const selection = query === 'tail' ? lines.slice(-limit) : lines.slice(0, limit);
        const output = selection.join('\n');
        return ok(output, { path: target, totalLines: lines.length, shownLines: selection.length });
      }
      if (query === 'git-status') {
        const parts = [['staged', '已暂存', 'git-staged'], ['unstaged', '未暂存', 'git-unstaged'],
          ['untracked', '未跟踪', 'git-untracked']] as const;
        const results = await Promise.all(parts.map(async ([key, label, command]) =>
          [key, label, await git(files, processes, tools, command, cwd, context)] as const));
        const failure = results.find(([, , result]) => !result.ok);
        const previews = Object.fromEntries(results.map(([key, , result]) => [key, result.preview ? result.preview.split('\n') : []]));
        const counts = Object.fromEntries(results.map(([key, , result]) => [key, result.count]));
        const outputFiles = results.flatMap(([, , result]) => result.outputFiles ?? []);
        return { ok: !failure, failure: failure?.[2].failure,
          text: results.map(([, label, result]) => label + ' ' + result.count + ' 项\n' + (result.text || '（无）')).join('\n\n'),
          value: { ...previews, counts }, ...(outputFiles.length ? { outputFiles, resources: outputFiles.map(item => item.resource) } : {}) };
      }
      const { count: _count, preview: _preview, ...result } = await git(files, processes, tools, query, cwd, context);
      return result;
    });
  }, true));
}
