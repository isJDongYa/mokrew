import { createHash, randomUUID } from 'node:crypto';
import type { Catalog } from '@mokrew/contracts/catalog';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { Operations } from '@mokrew/contracts/operations';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import { errorText, record, sessionPermissionMode, string } from '@mokrew/contracts/schema';
import type { ToolResult } from '@mokrew/contracts/schema';
import { sessionOwner, tool, ToolExecutionError } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import type { Environment } from '@mokrew/growth.environment/environment';
import type { ToolContext } from '@mokrew/contracts/tool';
import type { CapturedText } from '@mokrew/growth.resources/resources';
import type { IPty } from 'node-pty';
import { parseCmd } from './cmd-syntax.js';
import { checkNativeShell } from './native-shell-policy.js';
import type { NativeShellSyntax } from './native-shell-syntax.js';
import { parsePowerShell } from './powershell-syntax.js';
import { checkShell } from './shell-policy.js';
import { inspectNativeRisk, inspectShellCommand, type Risk } from './shell-risk.js';

type CommandExit = { code: number | null; signal: string | null };

function shellRun(processes: ProcessEnvironment, launch: ShellLaunch, cwd: string, signal: AbortSignal,
  track: (() => () => void) | undefined, onOutput: (channel: 'stdout' | 'stderr', chunk: Buffer) => void):
Promise<CommandExit> {
  signal.throwIfAborted();
  return new Promise((resolveResult, reject) => {
    const child = processes.startCommand(launch.path, launch.args, cwd, launch.env, launch.windowsVerbatimArguments);
    if (child.pid && track) child.once('close', track());
    const abort = () => { if (child.connected) child.send('cancel', () => {}) };
    const end = () => signal.removeEventListener('abort', abort);
    let result: CommandExit | undefined;
    let failure: Error | undefined;
    child.on('message', message => {
      if (!message || typeof message !== 'object') return;
      if ('error' in message) { failure ??= new Error(String(message.error)); return }
      if ('code' in message && 'signal' in message) {
        result = { code: typeof message.code === 'number' ? message.code : null,
          signal: typeof message.signal === 'string' ? message.signal : null };
      }
    });
    signal.addEventListener('abort', abort, { once: true });
    if (signal.aborted) abort();
    for (const channel of ['stdout', 'stderr'] as const) child[channel]!.on('data', (data: Buffer) => {
      if (failure) return;
      try { onOutput(channel, data) }
      catch (error) { failure = error instanceof Error ? error : new Error(String(error)); abort() }
    });
    child.once('error', error => { end(); reject(error) });
    child.once('close', () => {
      end();
      if (signal.aborted) { reject(signal.reason); return }
      if (failure) { reject(failure); return }
      if (!result) { reject(new Error('命令进程退出时未返回结果')); return }
      resolveResult(result);
    });
  });
}

function commandOutput(stdout: CapturedText, stderr: CapturedText, exit: CommandExit | undefined): ToolResult {
  const outputFiles = [stdout, stderr].flatMap(stream => stream.resource ? [{
    resource: stream.resource.id, name: stream.resource.name, bytes: stream.bytes, preview: stream.text,
  }] : []);
  const text = stdout.text + (stderr.text ? '\n' + stderr.text : '');
  const refs = outputFiles.map(file => file.name + ' 使用 file_read 读取资源 ' + file.resource);
  return { ok: exit?.code === 0, failure: exit?.code === 0 ? undefined : exit ? 'failed' : 'cancelled',
    summary: { code: exit?.code ?? null, signal: exit?.signal ?? null },
    text: refs.length ? [text, ...refs].join('\n') : text,
    value: { stdout: stdout.text, stderr: stderr.text, code: exit?.code ?? null, signal: exit?.signal ?? null },
    ...(outputFiles.length ? { outputFiles, resources: outputFiles.map(file => file.resource) } : {}) };
}

const text = { type: 'string' };

interface Terminal {
  id: string; sessionId?: string; homeWorkspaceId?: string; workspaceId?: string; cwd: string;
  pty: IPty; data: string; offset: number; active: boolean;
  exit?: { code: number; signal?: number };
  closed?: boolean;
}
type TerminalOwner = Pick<Terminal, 'sessionId' | 'homeWorkspaceId'>;
function belongsTo(terminal: Terminal, owner: TerminalOwner): boolean {
  return terminal.sessionId === owner.sessionId && terminal.homeWorkspaceId === owner.homeWorkspaceId;
}

export class Terminals {
  private readonly terminals = new Map<string, Terminal>();
  readonly listeners = new Set<() => void>();
  constructor(readonly tools: Pick<ToolKit, 'path' | 'plan' | 'register' | 'output' | 'capture'>, readonly catalog: Pick<Catalog, 'workspace'>,
    private readonly files: FileEnvironment, private readonly processes: ProcessEnvironment,
    private readonly environment: Pick<Environment, 'prepareShell' | 'track'>,
    readonly context: (args: Record<string, unknown>, signal: AbortSignal) => ToolContext,
    probe: ProcessEnvironment['probeCommand']) {
    tools.register(tool('terminal_run',
      '执行完整的本地 Shell 命令，支持管道、条件链和多行输入。所有会话模式都检查整条命令并拦截明确禁止的操作。只读模式只执行已判定为只读的命令，授权模式对其余操作请求授权，完全模式对高风险或无法核实的命令请求单次授权。',
      {
        command: { ...text, description: '使用运行端选定 Shell 的完整命令。Windows 支持 PowerShell 和 CMD，macOS 和 Linux 支持 POSIX 命令。' },
        cwd: { ...text, description: '命令的工作目录。默认使用会话的本地工作区，虚拟工作区须提供实际目录的绝对路径。' },
        timeoutMs: { type: 'integer', minimum: 1, maximum: 4_294_967_295 },
      }, ['command'], async (args, context) => {
      const command = string(args.command, '终端命令');
      const mode = context.callId === undefined ? 'full' : sessionPermissionMode(context.session);
      if (command.length > 128_000 || command.includes('\0')) throw new Error('命令超出可检查的长度或包含空字符');
      const workspace = this.workspace(context);
      const cwd = args.cwd ?? workspace?.path;
      if (cwd === undefined) throw new Error('当前会话没有默认工作目录，请提供实际目录的绝对 cwd');
      const target = tools.path(context, cwd);
      if (!this.files.statSync(target).isDirectory()) throw new Error('工作目录不可用');
      const timeout = args.timeoutMs;
      if (timeout !== undefined && (typeof timeout !== 'number' || !Number.isInteger(timeout) || timeout < 1 || timeout > 4_294_967_295)) {
        throw new Error('timeoutMs 必须是有效的正整数');
      }
      const workspaceId = context.session.workspaceId;
      const prepared = await this.environment.prepareShell(workspaceId, command, context.signal);
      const kind = prepared.shell.shell;
      if (kind === 'cmd' && target.startsWith('\\\\')) throw new Error('CMD 工作目录需要本地驱动器路径，UNC 目录请使用 PowerShell');
      let risk: Risk | undefined;
      let native: NativeShellSyntax | undefined;
      let parsed: ReturnType<typeof inspectShellCommand>['parsed'];
      if (context.callId !== undefined) {
        if (kind === 'powershell') {
          try { native = await parsePowerShell(processes, prepared.launch, command, context.signal) }
          catch (error) {
            context.signal.throwIfAborted();
            const fallback = inspectShellCommand(command).risk;
            risk = fallback?.action === 'block' ? fallback : { action: 'confirm', reason: errorText(error) };
          }
        } else if (kind === 'cmd') native = parseCmd(command);
        else ({ parsed, risk } = inspectShellCommand(command));
        if (native && (kind === 'powershell' || kind === 'cmd')) risk = inspectNativeRisk(kind, native);
      }
      if (risk?.action === 'block') throw new Error('危险命令已拦截。' + risk.reason);
      if (mode === 'read-only' && risk) throw new Error('只读模式拦截命令。' + risk.reason);
      const confirmOnce = risk?.action === 'confirm' || context.authorization?.once === true;
      const operation = mode === 'approval' || confirmOnce
        ? createHash('sha256').update(JSON.stringify([target, command, kind, prepared.shell.path])).digest('hex') : undefined;
      let checked: { launch: ShellLaunch } | { reason: string } | undefined;
      if (mode !== 'full' && !confirmOnce && !context.authorization) {
        if (parsed) checked = checkShell(files, probe, parsed, target, workspace?.path ?? target, prepared.shell.path);
        else if (native && (kind === 'cmd' || kind === 'powershell')) {
          try { checked = { launch: checkNativeShell(files, probe, kind, native, command, target, prepared.forCommand) } }
          catch (error) { checked = { reason: errorText(error) } }
        }
      }
      const launch = checked && 'launch' in checked ? checked.launch : undefined;
      if (mode === 'read-only' && !launch) {
        const shell = kind === 'powershell' ? 'PowerShell' : kind === 'cmd' ? 'CMD' : '';
        const reason = checked && 'reason' in checked ? checked.reason : '命令未确认为只读';
        throw new Error('只读模式拦截命令。' + (shell ? shell + ' · ' : '') + reason);
      }
      const approval = operation && !launch ? [{
        kind: 'operation' as const, value: operation,
        label: [risk?.reason, kind === 'cmd' || kind === 'powershell' ? prepared.shell.path : undefined, target, command]
          .filter(value => value !== undefined).join('\n'),
      }] : undefined;
      const plan = tools.plan(context, Boolean(launch), async () => {
        const signal = timeout === undefined ? context.signal : AbortSignal.any([context.signal, AbortSignal.timeout(timeout)]);
        const actual = launch ?? prepared.launch;
        const track = actual.path === prepared.launch.path ? () => this.track(prepared, workspaceId) : undefined;
        const streams = { stdout: tools.capture(context, 'stdout.txt'), stderr: tools.capture(context, 'stderr.txt') };
        try {
          const exit = await shellRun(this.processes, actual, target, signal, track, (channel, chunk) => {
            streams[channel].write(chunk);
            tools.output(context, channel, chunk);
          });
          return commandOutput(streams.stdout.finish(), streams.stderr.finish(), exit);
        } catch (error) {
          try {
            if (signal.aborted) {
              const result = commandOutput(streams.stdout.finish(), streams.stderr.finish(), undefined);
              throw new ToolExecutionError(error, result);
            }
            throw error;
          } finally {
            streams.stdout.discard();
            streams.stderr.discard();
          }
        }
      }, approval);
      return { ...plan, confirmOnce };
    }, 'per-call'));
  }
  private track(prepared: Awaited<ReturnType<Environment['prepareShell']>>, workspaceId?: string): () => void {
    const shell = this.environment.track('shell', prepared.shell, workspaceId);
    const node = prepared.node && this.environment.track('node', prepared.node, workspaceId);
    return () => { shell(); node?.() };
  }
  private workspace(context: ToolContext) {
    return context.session.workspaceId ? this.catalog.workspace(context.session.workspaceId) : undefined;
  }
  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }
  snapshot() { return { terminals: this.list().map(({ data: _data, ...terminal }) => terminal) } }
  private emit(): void { for (const listener of this.listeners) listener() }
  private get(id: string, owner?: TerminalOwner): Terminal {
    const item = this.terminals.get(id);
    if (!item || item.closed) throw new Error('终端已关闭');
    if (owner && !belongsTo(item, owner)) throw new Error('终端不属于当前会话');
    return item;
  }
  private describe(item: Terminal) {
    const { pty: _pty, closed: _closed, ...view } = item;
    return view;
  }
  list(owner?: TerminalOwner) {
    return [...this.terminals.values()].filter(item => !item.closed && (!owner || belongsTo(item, owner)))
      .map(item => this.describe(item));
  }
  read(id: string, owner?: TerminalOwner) { return this.describe(this.get(id, owner)) }
  async start(args: unknown, context: ToolContext) {
    const data = record(args);
    const workspace = this.workspace(context);
    const cwd = this.tools.path(context, data.cwd ?? workspace?.path);
    if (!this.files.statSync(cwd).isDirectory()) throw new Error('工作目录不可用');
    const workspaceId = context.session.workspaceId ?? context.homeWorkspaceId;
    const prepared = await this.environment.prepareShell(workspaceId, undefined, context.signal);
    context.signal.throwIfAborted();
    const id = randomUUID();
    const { launch } = prepared;
    const env = { ...launch.env, TERM: 'xterm-256color', COLORTERM: 'truecolor' };
    const pty = await this.processes.openTerminal(launch.path, launch.args, { cols: 80, rows: 24, cwd, env, name: 'xterm-256color' });
    if (context.signal.aborted) { pty.kill(); context.signal.throwIfAborted() }
    const untrack = this.track(prepared, workspaceId);
    const item: Terminal = { id, sessionId: sessionOwner(context), homeWorkspaceId: context.homeWorkspaceId,
      workspaceId: context.session.workspaceId, cwd, pty, data: '', offset: 0, active: true };
    this.terminals.set(id, item);
    pty.onData(data => {
      if (item.closed) return;
      item.data += data;
      const overflow = Math.max(0, item.data.length - 240_000);
      if (overflow) { item.offset += overflow; item.data = item.data.slice(overflow) }
      this.emit();
    });
    pty.onExit(exit => {
      untrack();
      item.exit = { code: exit.exitCode, signal: exit.signal };
      item.active = false;
      if (item.closed) this.terminals.delete(id);
      this.emit();
    });
    this.emit();
    return this.describe(item);
  }
  write(id: string, value: unknown, owner?: TerminalOwner): void {
    const terminal = this.get(id, owner);
    if (!terminal.active) throw new Error('终端进程已经结束');
    if (typeof value !== 'string' || !value.length) throw new Error('终端输入无效');
    terminal.pty.write(value);
  }
  resize(id: string, cols: unknown, rows: unknown, owner?: TerminalOwner): void {
    if (typeof cols !== 'number' || typeof rows !== 'number'
      || !Number.isInteger(cols) || !Number.isInteger(rows) || cols < 2 || rows < 2) throw new Error('终端尺寸无效');
    const terminal = this.get(id, owner);
    if (terminal.active) terminal.pty.resize(cols, rows);
  }
  stop(id: string, owner?: TerminalOwner): void {
    const item = this.get(id, owner);
    if (item.active) item.pty.kill();
    this.emit();
  }
  closeTerminal(id: string, owner?: TerminalOwner): void {
    const item = this.get(id, owner);
    if (item.active) item.pty.kill();
    item.closed = true;
    if (!item.active) this.terminals.delete(id);
    this.emit();
  }
  async close(): Promise<void> {
    const active = [...this.terminals.values()].filter(item => item.active);
    await Promise.allSettled(active.map(item => new Promise<void>(resolve => {
      const escalation = setTimeout(() => { if (item.active) item.pty.kill('SIGKILL') }, 1000);
      const listener = item.pty.onExit(() => {
        listener.dispose();
        clearTimeout(escalation);
        resolve();
      });
      item.pty.kill();
    })));
    this.terminals.clear();
  }
}

function scope(owner: Terminals, args: Record<string, unknown>, signal: AbortSignal): TerminalOwner | undefined {
  if (args.session === undefined && args.homeWorkspace === undefined) return undefined;
  const context = owner.context(args, signal);
  return { sessionId: sessionOwner(context), homeWorkspaceId: context.homeWorkspaceId };
}

export const terminalOperations = {
  'terminal.list': (owner, args, signal) => owner.list(scope(owner, args, signal)),
  'terminal.start': (owner, args, signal) => owner.start(args, owner.context(args, signal)),
  'terminal.read': (owner, args, signal) => owner.read(string(args.id, '终端 ID'), scope(owner, args, signal)),
  'terminal.write': (owner, args, signal) => owner.write(string(args.id, '终端 ID'), args.input, scope(owner, args, signal)),
  'terminal.resize': (owner, args, signal) => owner.resize(string(args.id, '终端 ID'), args.cols, args.rows, scope(owner, args, signal)),
  'terminal.stop': (owner, args, signal) => owner.stop(string(args.id, '终端 ID'), scope(owner, args, signal)),
  'terminal.close': (owner, args, signal) => owner.closeTerminal(string(args.id, '终端 ID'), scope(owner, args, signal)),
} satisfies Operations<Terminals>;
