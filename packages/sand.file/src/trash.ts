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
import { isAbsolute, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';

const runFile = promisify(execFile);

function trashCommand(path: string): [program: string, args: string[]] {
  switch (process.platform) {
    case 'darwin':
      return [fileURLToPath(new URL('./trash-macos', import.meta.url)), [path]];
    case 'linux':
      return ['gio', ['trash', '--', path]];
    case 'win32': {
      const windows = process.env.SystemRoot;
      if (!windows || !isAbsolute(windows)) throw new Error('找不到 Windows 系统 PowerShell');
      const script = fileURLToPath(new URL('./trash-windows.ps1', import.meta.url));
      return [join(windows, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'),
        ['-NoLogo', '-NoProfile', '-NonInteractive', '-Sta', '-ExecutionPolicy', 'RemoteSigned', '-File', script,
          Buffer.from(path, 'utf8').toString('base64')]];
    }
    default:
      throw new Error('当前平台没有系统垃圾桶支持');
  }
}

export async function trashItem(path: string, signal: AbortSignal): Promise<void> {
  if (!isAbsolute(path)) throw new Error('移到垃圾桶需要绝对路径');
  const [program, args] = trashCommand(path);
  try {
    await runFile(program, args, { signal, windowsHide: true, maxBuffer: 64 * 1024 });
  } catch (error) {
    signal.throwIfAborted();
    const missing = error instanceof Error && 'code' in error && error.code === 'ENOENT';
    const stderr = error instanceof Error && 'stderr' in error && typeof error.stderr === 'string' ? error.stderr.trim() : undefined;
    const detail = missing ? `找不到系统垃圾桶程序 ${program}` : stderr;
    throw new Error(detail ? '无法移到系统垃圾桶。' + detail : '无法移到系统垃圾桶', { cause: error });
  }
}
