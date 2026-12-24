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
import { rejectIfAborted } from '@mokrew/contracts/diagnostics';
import { isObject } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { isAbsolute, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { WaylandComputer, waylandSession } from './wayland.js';

type Data = Record<string, unknown>;
export type NativeAction = 'status' | 'request' | 'windows' | 'screen' | 'inspect' | 'focus' | 'click' | 'drag' | 'scroll' | 'press' | 'type';
const png = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);

export class NativeComputer {
  readonly platform = process.platform;
  private wayland?: WaylandComputer;
  constructor(private readonly directory: string, private readonly files: FileEnvironment,
    private readonly processes: ProcessEnvironment) {}

  async call(action: NativeAction, args: Data, signal: AbortSignal): Promise<Data> {
    signal.throwIfAborted();
    const request = JSON.stringify({ ...args, action });
    const path = (name: string) => fileURLToPath(new URL('./' + name, import.meta.url));
    let command: string;
    let argv: string[];
    switch (process.platform) {
      case 'darwin':
        command = path('computer-macos');
        argv = [request];
        break;
      case 'win32': {
        const windows = process.env.SystemRoot;
        if (!windows || !isAbsolute(windows)) throw new Error('找不到 Windows 系统 PowerShell。');
        command = join(windows, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
        argv = ['-NoLogo', '-NoProfile', '-NonInteractive', '-Mta', '-ExecutionPolicy', 'RemoteSigned', '-File', path('computer-windows.ps1'),
          Buffer.from(request, 'utf8').toString('base64')];
        break;
      }
      case 'linux':
        command = ['/usr/bin/python3', '/usr/local/bin/python3'].find(candidate => this.files.existsSync(candidate)) ?? '';
        if (!command) throw new Error('Linux 桌面操作需要系统 Python 3、libX11 和 XTEST。');
        if (waylandSession(process.env)) {
          this.wayland ??= new WaylandComputer(this.processes.spawn, command, path('computer-wayland.py'));
          return this.wayland.call({ ...args, action }, signal);
        }
        argv = ['-I', path('computer-linux.py'), request];
        break;
      default: throw new Error('此平台没有桌面操作驱动。');
    }
    const timeLimit = AbortSignal.timeout(action === 'request' ? 90_000 : 25_000);
    const abort = AbortSignal.any([signal, timeLimit]);
    return new Promise((resolve, reject) => {
      let output = Buffer.alloc(0);
      let failure: Error | undefined;
      const child = this.processes.spawn(command, argv, { stdio: ['ignore', 'pipe', 'ignore'], signal: abort, windowsHide: true });
      child.stdout.on('data', (chunk: Buffer) => {
        if (failure) return;
        if (output.length + chunk.length > 1_048_576) {
          failure = new Error('桌面驱动返回的结果超出大小限制。');
          child.kill();
        } else output = Buffer.concat([output, chunk]);
      });
      child.once('error', () => {
        failure ??= new Error('无法启动桌面驱动。');
      });
      child.once('close', code => {
        if (rejectIfAborted(signal,reject))return;
        if (timeLimit.aborted) { reject(new DOMException('桌面驱动未及时返回结果。', 'TimeoutError')); return }
        if (failure) { reject(failure); return }
        let result: Data | undefined;
        try {
          const value:unknown=JSON.parse(output.toString('utf8'));
          if(isObject(value))result=value;
        } catch { /* Report a bounded diagnostic below. */ }
        if (!result) {
          reject(new Error('桌面驱动没有返回有效结果。')); return;
        }
        if (typeof result.error === 'string') { reject(new Error(result.error.slice(0, 1000))); return }
        if (code !== 0) { reject(new Error('桌面驱动退出。')); return }
        resolve(result);
      });
    });
  }

  async close(): Promise<void> { await this.wayland?.close() }

  async capture(display: string | undefined, signal: AbortSignal, windowId?: string): Promise<{ geometry: Data; bytes: Buffer }> {
    const temporary = join(this.directory, randomUUID());
    this.files.mkdirSync(temporary, { recursive: true, mode: 0o700 });
    try {
      const path = join(temporary, 'frame.png');
      const geometry = await this.call('screen', { display, windowId, path, maxWidth: 1920, maxHeight: 1920 }, signal);
      const info = this.files.statSync(path);
      if (!info.isFile() || info.size < 24 || info.size > 16 * 1024 * 1024) throw new Error('桌面截图大小无效。');
      const bytes = this.files.readFileSync(path);
      if (!bytes.subarray(0, 8).equals(png) || bytes.readUInt32BE(16) !== geometry.pixelWidth || bytes.readUInt32BE(20) !== geometry.pixelHeight) {
        throw new Error('桌面截图与显示器尺寸不一致。');
      }
      return { geometry, bytes };
    } finally {
      this.files.rmSync(temporary, { recursive: true, force: true });
    }
  }
}
