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
import { optionalField, omitUndefined, evictOldest } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { isAbsolute } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import headless, { type Terminal } from '@xterm/headless';
import type { ProcessEnvironment } from '@mokrew/contracts/environment';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import type { PermissionMode, ToolResult } from '@mokrew/contracts/schema';
import type { ToolContext } from '@mokrew/contracts/tool';
import type { CapturedText, TextCapture } from '@mokrew/growth.resources/resources';
import type { PreparedShell } from './command-policy.js';
import { ConptyOutput } from './conpty-output.js';

export type TerminalOwner = { sessionId?: string; homeWorkspaceId?: string };
export type Presentation = 'background' | 'dock' | 'window' | 'external';
export type TerminalLocation = {
  presentation: Presentation; connectionId?: string; applicationId?: string; windowId?: string; title?: string; number: number;
};
type Exit = { code: number | null; signal: string | number | null };
type RunStatus = 'starting' | 'running' | 'exited' | 'interrupted' | 'uncertain';
interface Run {
  id: string; cwd: string; status: RunStatus; capture: TextCapture; tail: string; bytes: number;
  exit?: Exit; output?: CapturedText; captureError?: string; interruption?: 'cancelled' | 'timed-out';
  permission?: PermissionMode; sentInterrupt?: boolean; conpty?: ConptyOutput; heading?: string;
  timer?: NodeJS.Timeout; cancelTicket?: () => void; done: Promise<void>; complete(): void;
}
const maxDisplayCharacters = 240_000;
const terminalRows = 24;
const terminalCols = 80;

export class TerminalSession {
  readonly id = randomUUID();
  readonly display: Terminal;
  readonly runs = new Map<string, Run>();
  readonly exitWaiters = new Set<() => void>();
  private readonly readyWaiters = new Set<() => void>();
  private remainder = '';
  private prompt: 'waiting' | 'ready' | 'editing' | 'invalid' = 'waiting';
  private initialized = false;
  private data = '';
  private offset = 0;
  private job: Run | undefined;
  private ownExit?: Exit;
  closed = false;
  cwd: string;
  location: TerminalLocation;
  revision = 0;

  constructor(readonly shell: Awaited<ReturnType<ProcessEnvironment['openShellTerminal']>>,
    readonly prepared: PreparedShell, readonly owner: TerminalOwner, readonly workspaceId: string | undefined,
    cwd: string, location: TerminalLocation, private readonly changed: () => void,
    private readonly directory: (path: string) => string) {
    this.cwd = cwd;
    this.location = location;
    this.display = new headless.Terminal({ allowProposedApi: true,
      cols: this.columns || terminalCols, rows: this.rows || terminalRows, scrollback: 4000 });
    shell.pty.onData(data => this.consume(data));
    shell.pty.onExit(({ exitCode, signal }) => {
      this.ownExit = { code: exitCode, signal: signal ?? null };
      this.prompt = 'invalid';
      if (this.remainder) this.output(this.remainder);
      this.remainder = '';
      if (this.job) this.finish(this.job, 'uncertain');
      for (const waiter of this.readyWaiters) waiter();
      for (const waiter of this.exitWaiters) waiter();
      try { this.shell.dispose() } catch { /* The shell has exited and cannot run another task. */ }
      this.changed();
    });
  }

  get active(): boolean { return this.ownExit === undefined }
  get title(): string | undefined {
    return this.location.title && [this.location.title, this.cwd].join(' · ').replace(/[\x00-\x1f\x7f-\x9f]/gu, '');
  }
  get working(): boolean { return Boolean(this.job) }
  get idle(): boolean { return this.active && this.prompt === 'ready' && !this.job }
  get pid(): number { return this.shell.pty.pid }
  get columns(): number { return this.shell.pty.cols }
  get rows(): number { return this.shell.pty.rows }
  get runningPermission(): PermissionMode | undefined { return this.job?.permission }

  describe() {
    return omitUndefined({ id: this.id, ...this.owner, workspaceId: this.workspaceId, cwd: this.cwd,
      ...this.location, title: this.title, pid: this.pid, shell: this.prepared.shell.path, active: this.active && !this.closed, exit: this.ownExit,
      status: this.closed ? 'closed' : !this.active ? 'exited' : this.job ? 'running' : this.idle ? 'idle' : this.initialized ? 'busy' : 'starting',
      runId: this.closed ? undefined : this.job?.id, columns: this.columns, rows: this.rows, offset: this.offset });
  }
  transcript() { return { ...this.describe(), data: this.data } }

  async waitUntilReady(signal: AbortSignal): Promise<void> {
    if (this.prompt === 'waiting' && !this.job && this.active) {
      const { promise: ready, resolve: wake } = Promise.withResolvers<void>();
      this.readyWaiters.add(wake);
      try { await Promise.race([ready, delay(4500, undefined, { signal, ref: false })]) }
      finally { this.readyWaiters.delete(wake) }
    }
    signal.throwIfAborted();
    if (!this.idle) throw new Error(this.active
      ? '终端正在忙或提示符尚未就绪。返回空闲的 Shell 提示符后可执行命令。' : '终端进程已经结束');
  }

  startRun(launch: ShellLaunch, cwd: string, source: string, capture: TextCapture, options: {
    readOnly: boolean; timeout?: number; permission?: PermissionMode;
  }): Run {
    if (!this.idle) throw new Error('终端不在空闲提示符，命令未执行');
    const id = randomUUID();
    const { promise: done, resolve: complete } = Promise.withResolvers<void>();
    const run: Run = { id, cwd, status: 'starting', capture, tail: '', bytes: 0, done, complete, ...optionalField('permission', options.permission) };
    run.heading = '\x1b[36m[Agent]\x1b[0m $ ' + source.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/gu, '').replaceAll('\n', '\r\n') + '\r\n';
    this.runs.set(id, run);
    if (this.runs.size > 128) evictOldest(this.runs);
    this.job = run;
    this.prompt = 'waiting';
    this.revision++;
    try {
      run.cancelTicket = this.shell.run(id, launch, cwd, source, !options.readOnly);
    } catch (error) {
      this.finish(run, 'uncertain');
      throw error;
    }
    run.timer = setTimeout(() => {
      if (this.job !== run) return;
      if (run.status !== 'starting') return;
      this.finish(run, 'uncertain');
      this.shell.pty.write('\x03');
    }, 7000);
    run.timer.unref();
    run.done.then(() => clearTimeout(run.timer));
    if (options.timeout !== undefined) {
      const deadline = setTimeout(() => { if (this.job === run) this.interrupt(run.id, 'timed-out') }, options.timeout);
      deadline.unref();
      void run.done.then(() => clearTimeout(deadline));
    }
    this.changed();
    return run;
  }

  async runResult(id: string, waitMs: number, signal: AbortSignal,
    onCompletion?: ToolContext['onTerminalCompletion']): Promise<ToolResult> {
    const run = this.runs.get(id);
    if (!run) throw new Error('终端任务不存在或已过期');
    if (waitMs && (run.status === 'running' || run.status === 'starting')) {
      await Promise.race([run.done, delay(waitMs, undefined, { signal, ref: false })]);
    }
    if (run.status === 'starting' || run.status === 'running') {
      onCompletion?.(run.done.then(() => this.result(run)));
    }
    return this.result(run);
  }

  private result(run: Run): ToolResult {
    const output = run.output;
    const preview = run.conpty?.preview() ?? '';
    const resource = output?.resource;
    const summary = { id: this.id, number: this.location.number, runId: run.id, status: run.status, cwd: run.cwd, code: run.exit?.code ?? null,
      signal: run.exit?.signal ?? null, bytes: output?.bytes ?? run.bytes + Buffer.byteLength(preview) };
    const pending = run.status === 'starting' || run.status === 'running';
    const ok = !run.captureError && (pending || run.status === 'exited' && run.exit?.code === 0);
    const text = output?.text ?? (run.tail + preview).slice(-6000);
    return { ok, summary, value: summary,
      ...(!(ok) && { failure: run.status === 'interrupted' ? run.interruption ?? 'cancelled' : 'failed' }),
      text: [text, run.captureError, pending ? '命令正在执行，可按 runId 继续读取。' : undefined,
        run.status === 'uncertain' ? '无法确认终端命令是否完成，请先检查终端。' : undefined,
        resource ? '完整输出使用 file_read 读取资源 ' + resource.id : undefined].filter(Boolean).join('\n'),
      ...(resource ? { resources: [resource.id], outputFiles: [{ resource: resource.id, name: resource.name,
        bytes: output.bytes, preview: output.text }] } : {}) };
  }

  async text(history: boolean, count: number): Promise<string> {
    await new Promise<void>(resolve => this.display.write('', resolve));
    const buffer = this.display.buffer.active;
    const bottom = Math.min(buffer.length, buffer.baseY + this.display.rows);
    const top = history ? Math.max(0, bottom - count) : Math.max(buffer.baseY, bottom - count);
    const lines: string[] = [];
    for (let line = top; line < bottom; line++) lines.push(buffer.getLine(line)?.translateToString(true) ?? '');
    return lines.join('\n').trimEnd();
  }
  write(input: string): void {
    if (!this.active) throw new Error('终端进程已经结束');
    if (this.job?.status === 'starting') throw new Error('终端正在交接前台任务');
    if (this.job && input.includes('\x03')) this.job.sentInterrupt = true;
    // Redrawing the current line does not change it. In particular, do not
    // release a user's draft, or turn an empty prompt into a busy one.
    if (!this.job && !/^\x0c+$/u.test(input)) {
      // A paste can submit one line while leaving the next one under edit.
      this.prompt = /[\r\n\x03]$/u.test(input) ? 'waiting' : 'editing';
      this.revision++;
    }
    this.shell.pty.write(input);
    this.changed();
  }
  resize(cols: number, rows: number): void {
    if (!this.active || this.columns === cols && this.rows === rows) return;
    this.shell.pty.resize(cols, rows);
    this.display.resize(cols, rows);
    this.job?.conpty?.resize(cols, rows);
    this.changed();
  }
  interrupt(runId?: string, reason: 'cancelled' | 'timed-out' = 'cancelled'): void {
    if (!this.active || runId && this.job?.id !== runId) throw new Error('没有对应的活动终端任务');
    if (this.job) {
      if (this.job.interruption) return;
      this.job.interruption = reason;
      if (this.job.status === 'starting') this.job.cancelTicket?.();
    }
    this.prompt = 'waiting';
    this.shell.pty.write('\x03');
    this.changed();
  }
  stop(): void { if (this.active) this.shell.pty.kill() }
  release(): void {
    if (this.closed) return;
    this.closed = true;
    this.stop();
    this.display.write('', () => this.display.dispose());
  }
  async shutdown(): Promise<void> {
    // ConPTY enumerates the attached processes asynchronously before killing
    // them. Only the exit event confirms the shell has released its cwd.
    const exited = this.active ? new Promise<void>(done => this.exitWaiters.add(done)) : undefined;
    const escalate = exited && process.platform !== 'win32' ? setTimeout(() => {
      if (this.active) this.shell.pty.kill('SIGKILL');
    }, 1000) : undefined;
    try {
      this.release();
      await exited;
      // An exit frame may already have queued the last xterm write.
      await Promise.all([...this.runs.values()].map(run => run.done));
    } finally { clearTimeout(escalate) }
  }

  private consume(value: string): void {
    let text = this.remainder + value;
    this.remainder = '';
    const marker = this.shell.marker;
    const end = '\x07';
    while (text) {
      const start = text.indexOf(marker);
      if (start < 0) {
        let count = Math.min(marker.length - 1, text.length);
        while (count > 0 && !marker.startsWith(text.slice(-count))) count--;
        if (count > 0) this.remainder = text.slice(-count);
        this.output(text.slice(0, text.length - count));
        break;
      }
      this.output(text.slice(0, start));
      const stop = text.indexOf(end, start + marker.length);
      if (stop < 0) {
        if (text.length - start <= 16_384) this.remainder = text.slice(start);
        else this.output(text.slice(start + marker.length));
        break;
      }
      this.frame(text.slice(start + marker.length, stop));
      text = text.slice(stop + 1);
    }
    this.changed();
  }
  private output(text: string): void {
    if (!text) return;
    this.data += text;
    const overflow = Math.max(0, this.data.length - maxDisplayCharacters);
    if (overflow) { this.offset += overflow; this.data = this.data.slice(overflow) }
    if (!this.closed) this.display.write(text);
    const run = this.job;
    if (run?.status !== 'running') return;
    if (run.conpty) run.conpty.write(text);
    else this.save(run, text);
  }
  private save(run: Run, text: string): void {
    if (!text) return;
    const bytes = Buffer.from(text);
    run.bytes += bytes.length;
    run.tail = (run.tail + text).slice(-6000);
    if (!run.captureError) {
      try { run.capture.write(bytes) }
      catch (error) { run.captureError = '终端输出保存失败。' + String(error) }
    }
  }
  private frame(value: string): void {
    if (value.startsWith('cwd;')) {
      if (this.job) this.finish(this.job, this.job.interruption ? 'interrupted' : 'uncertain');
      const path = value.slice(4);
      try {
        if (!isAbsolute(path)) throw new Error('无效的终端目录');
        this.cwd = this.directory(path);
        // The shell emits its prompt after the job's exit frame. A user may already
        // have typed into the PTY by the time that older prompt is delivered.
        if (this.prompt !== 'editing') this.prompt = 'ready';
      } catch { this.prompt = 'invalid' }
      this.revision++;
      this.initialized = true;
      for (const waiter of this.readyWaiters) waiter();
      return;
    }
    const [action, id, code, signal] = value.split(';');
    const run = this.job;
    if (!run || run.id !== id) return;
    if (action === 'start' && run.status === 'starting') {
      clearTimeout(run.timer);
      if (process.platform === 'win32' && !this.closed) {
        run.conpty = new ConptyOutput(this.display, text => this.save(run, text));
      }
      // ConPTY may deliver OSC before earlier painted cells. Render our own
      // heading at this boundary, outside both the PTY and the job capture.
      if (run.heading) this.output(run.heading);
      delete run.heading;
      run.status = 'running';
      if (run.interruption) this.shell.pty.write('\x03');
    } else if (action === 'drain' && run.status === 'running') {
      // The child has closed. Releasing this one-use ticket acknowledges the
      // frame without injecting input into the interactive console.
      try { run.cancelTicket?.(); delete run.cancelTicket }
      catch (error) { run.captureError = '终端任务清理失败。' + String(error) }
    } else if (action === 'drain-timeout' && run.status === 'running') {
      this.finish(run, 'uncertain');
    } else if (action === 'exit' && run.status === 'running') {
      run.exit = { code: code && /^[+-]?\d+$/u.test(code) ? Number(code) : null, signal: signal || null };
      // Windows reports STATUS_CONTROL_C_EXIT as a 32-bit process exit code.
      // Preserve the actual code and don't treat a Ctrl+C handled by the app
      // (for instance a raw-mode keystroke) as an interrupted command.
      const result = run.exit.code;
      const interrupted = run.interruption || signal === 'SIGINT' || run.sentInterrupt
        && result !== null && (result === 130 || (result >>> 0) === 0xc000013a);
      this.finish(run, interrupted ? 'interrupted' : 'exited');
    }
  }
  private finish(run: Run, status: RunStatus): void {
    clearTimeout(run.timer);
    if (this.job === run) this.job = undefined;
    try { run.cancelTicket?.() }
    catch (error) { run.captureError ??= '终端任务清理失败。' + String(error) }
    if (run.conpty) run.conpty.finish(() => this.complete(run, status));
    else this.complete(run, status);
  }
  private complete(run: Run, status: RunStatus): void {
    delete run.conpty;
    run.status = status;
    try {
      if (!run.captureError) run.output = run.capture.finish();
    } catch (error) {
      run.captureError ??= '终端输出保存失败。' + String(error);
    } finally {
      if (run.captureError) { try { run.capture.discard() } catch { /* Keep the original output error. */ } }
      run.complete();
    }
  }
}
