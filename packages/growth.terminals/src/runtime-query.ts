import { hostname, release, userInfo } from 'node:os';
import { delimiter, isAbsolute, join } from 'node:path';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { ToolResult, Workspace } from '@mokrew/contracts/schema';
import { strings } from '@mokrew/contracts/schema';

const defaultQueries = ['workspace', 'runtime', 'whoami', 'date'] as const;
export const runtimeQueries = [...defaultQueries, 'which'] as const;

export function programPaths(files: FileEnvironment, program: string): string[] {
  const folders = (process.env.PATH ?? '').split(delimiter).filter(isAbsolute);
  const suffixes = process.platform === 'win32' && !/\.[a-z\d]+$/iu.test(program)
    ? (process.env.PATHEXT ?? '.EXE;.COM;.CMD;.BAT').split(';').filter(Boolean) : [''];
  return [...new Set(folders.flatMap(folder => suffixes.flatMap(suffix => {
    try {
      const path = files.realpathSync(join(folder, program + suffix));
      const info = files.statSync(path);
      return info.isFile() && (process.platform === 'win32' || Boolean(info.mode & 0o111)) ? [path] : [];
    } catch { return [] }
  })))];
}

export function runtimeQuery(files: FileEnvironment, workspace: Workspace | undefined, args: Record<string, unknown>): () => ToolResult {
  const requested: readonly string[] = args.queries === undefined ? defaultQueries : strings(args.queries, '环境查询');
  if (!requested.length) throw new Error('请至少指定一项环境查询');
  const programs = [...new Set(strings(args.programs, '程序名'))];
  if (requested.includes('which')) {
    if (!programs.length || programs.some(program => !/^[a-z\d_][a-z\d_.+-]{0,79}$/iu.test(program))) {
      throw new Error('which 需要一个或多个程序名');
    }
  } else if (args.programs !== undefined) throw new Error('programs 用于 which 查询');

  const readers = {
    workspace: () => ({ id: workspace?.id ?? null, name: workspace?.name ?? null,
      path: workspace?.path ?? null, defaultCwd: workspace?.path ?? null }),
    runtime: () => ({ platform: process.platform, arch: process.arch, release: release(), hostname: hostname(),
      node: process.versions.node, electron: process.versions.electron }),
    whoami: () => userInfo().username,
    date: () => new Date().toISOString(),
    which: () => Object.fromEntries(programs.map(program => [program, programPaths(files, program)])),
  };
  const queries = [...new Set(requested)].map(query => {
    if (!Object.hasOwn(readers, query)) throw new Error('未知运行环境查询 ' + query);
    return query as keyof typeof readers;
  });
  return () => {
    const value = Object.fromEntries(queries.map(query => [query, readers[query]()]));
    return { ok: true, text: JSON.stringify(value, null, 2), value };
  };
}
