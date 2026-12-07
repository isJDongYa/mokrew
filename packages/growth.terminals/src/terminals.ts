import { createHash, randomUUID } from 'node:crypto';
import type { Catalog } from '@mokrew/contracts/catalog';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { Operations } from '@mokrew/contracts/operations';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import { record, sessionPermissionMode, string } from '@mokrew/contracts/schema';
import type { ToolResult } from '@mokrew/contracts/schema';
import { sessionOwner, tool, ToolExecutionError } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import type { Environment } from '@mokrew/growth.environment/environment';
import type { ToolContext } from '@mokrew/contracts/tool';
import type { CapturedText } from '@mokrew/growth.resources/resources';
import type { IPty } from 'node-pty';
import { runtimeQueries, runtimeQuery } from './runtime-query.js';
import { checkShell } from './shell-policy.js';

type CommandExit = { code: number | null; signal: string | null };

function shellRun(processes: ProcessEnvironment, launch: ShellLaunch, cwd: string, signal: AbortSignal,
  track: (() => () => void) | undefined, onOutput: (channel: 'stdout' | 'stderr', chunk: Buffer) => void):
Promise<CommandExit> {
  signal.throwIfAborted();
  return new Promise((resolveResult, reject) => {
    const child = processes.startCommand(launch.path, launch.args, cwd, launch.env);
    if (child.pid && track) child.once('close', track());
    const abort = () => { if (child.connected) child.disconnect() };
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
      '执行本地 Shell 命令，包括 Git 查询、管道、条件链和多行命令。省略 command 时查询环境，默认返回工作区、运行环境、用户名和时间。queries 可组合查询，which 配合 programs 批量查程序路径。只读和授权模式可自动执行通过检查的命令。',
      {
        command: { ...text, description: '完整的 Shell 命令。通过检查的只读命令使用可移植的 Shell 语法。' },
        cwd: { ...text, description: '命令的工作目录，默认使用会话工作区。' },
        timeoutMs: { type: 'integer', minimum: 1, maximum: 4_294_967_295 },
        queries: { type: 'array', items: { type: 'string', enum: runtimeQueries } },
        programs: { type: 'array', items: text, description: 'which 要查询的程序名列表。' },
      }, [], (args, context) => {
      if (args.command === undefined) {
        if (args.cwd !== undefined || args.timeoutMs !== undefined) throw new Error('cwd 和 timeoutMs 需要和 command 一起传入');
        return tools.plan(context, true, runtimeQuery(files, this.workspace(context), args));
      }
      if (args.queries !== undefined || args.programs !== undefined) throw new Error('每次调用请选择执行命令或查询环境');
      const command = string(args.command, '终端命令');
      const workspace = this.workspace(context);
      const cwd = args.cwd ?? workspace?.path;
      const target = tools.path(context, cwd);
      if (!this.files.statSync(target).isDirectory()) throw new Error('工作目录不可用');
      const timeout = args.timeoutMs;
      if (timeout !== undefined && (typeof timeout !== 'number' || !Number.isInteger(timeout) || timeout < 1 || timeout > 4_294_967_295)) {
        throw new Error('timeoutMs 必须是有效的正整数');
      }
      const mode = context.callId === undefined ? 'full' : sessionPermissionMode(context.session);
      const operation = mode === 'approval' ? createHash('sha256').update(JSON.stringify([target, command])).digest('hex') : undefined;
      const pending = mode === 'approval' && context.authorization?.targets.some(item => item.kind === 'operation' && item.value === operation);
      const checked = mode === 'full' || pending ? undefined : checkShell(files, probe, command, target, workspace?.path ?? target);
      if (mode === 'read-only' && checked && 'reason' in checked) throw new Error('只读模式拦截命令。' + checked.reason);
      const launch = checked && 'launch' in checked ? checked.launch : undefined;
      const approval = operation && !launch ? [{
        kind: 'operation' as const, value: operation,
        label: target + '\n' + command,
      }] : undefined;
      return tools.plan(context, Boolean(launch), async () => {
        const workspaceId = context.session.workspaceId;
        const signal = timeout === undefined ? context.signal : AbortSignal.any([context.signal, AbortSignal.timeout(timeout)]);
        const prepared = launch ? undefined : await this.environment.prepareShell(workspaceId, command, signal);
        const streams = { stdout: tools.capture(context, 'stdout.txt'), stderr: tools.capture(context, 'stderr.txt') };
        try {
          const exit = await shellRun(this.processes, launch ?? prepared!.launch, target, signal, prepared && (() => this.track(prepared, workspaceId)), (channel, chunk) => {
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
