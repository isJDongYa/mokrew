import { createHash, randomUUID } from 'node:crypto';
import type { Catalog } from '@mokrew/contracts/catalog';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { Operations } from '@mokrew/contracts/operations';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import { record, string } from '@mokrew/contracts/schema';
import { sessionOwner, tool } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import type { Environment } from '@mokrew/growth.environment/environment';
import type { ToolContext } from '@mokrew/contracts/tool';
import type { IPty } from 'node-pty';
import { installQueries } from './query.js';

function shellRun(processes: ProcessEnvironment, launch: ShellLaunch, cwd: string, signal: AbortSignal,
  track: () => () => void, onOutput: (channel: 'stdout' | 'stderr', chunk: Buffer) => void):
Promise<{ stdout: string; stderr: string; code: number | null; signal: string | null }> {
  signal.throwIfAborted();
  return new Promise((resolveResult, reject) => {
    const child = processes.startCommand(launch.path, launch.args, cwd, launch.env);
    if (child.pid) child.once('close', track());
    const stdout: Buffer[] = [];
    const stderr: Buffer[] = [];
    const abort = () => { if (child.connected) child.disconnect() };
    const end = () => signal.removeEventListener('abort', abort);
    let result: { code: number | null; signal: string | null } | undefined;
    child.on('message', message => {
      if (!message || typeof message !== 'object') return;
      if ('error' in message) { reject(new Error(String(message.error))); return }
      if ('code' in message && 'signal' in message) {
        result = { code: typeof message.code === 'number' ? message.code : null,
          signal: typeof message.signal === 'string' ? message.signal : null };
      }
    });
    signal.addEventListener('abort', abort, { once: true });
    if (signal.aborted) abort();
    child.stdout!.on('data', (data: Buffer) => { stdout.push(data); onOutput('stdout', data) });
    child.stderr!.on('data', (data: Buffer) => { stderr.push(data); onOutput('stderr', data) });
    child.once('error', error => { end(); reject(error) });
    child.once('close', () => {
      end();
      if (signal.aborted) { reject(signal.reason); return }
      if (!result) { reject(new Error('命令进程退出时未返回结果')); return }
      resolveResult({ stdout: Buffer.concat(stdout).toString(), stderr: Buffer.concat(stderr).toString(), ...result });
    });
  });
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
  constructor(readonly tools: Pick<ToolKit, 'path' | 'plan' | 'register' | 'output'>, readonly catalog: Pick<Catalog, 'workspace'>,
    private readonly files: FileEnvironment, private readonly processes: ProcessEnvironment,
    private readonly environment: Pick<Environment, 'prepareShell' | 'track'>,
    readonly context: (args: Record<string, unknown>, signal: AbortSignal) => ToolContext) {
    installQueries(tools, files, processes, id => catalog.workspace(id).path);
    tools.register(tool('terminal_run', '在运行端的实际 Shell 中执行一条命令。固定的只读查询请用 terminal_query。', {
      command: text, cwd: text,
    }, ['command'], (args, context) => {
      const command = string(args.command, '终端命令');
      const cwd = args.cwd ?? this.workspace(context)?.path;
      const target = tools.path(context, cwd);
      if (!this.files.statSync(target).isDirectory()) throw new Error('工作目录不可用');
      const ruleKey = createHash('sha256').update(JSON.stringify([target, command])).digest('hex');
      return tools.plan(context, false, async () => {
        const workspaceId = context.session.workspaceId;
        const prepared = await this.environment.prepareShell(workspaceId, command, context.signal);
        const result = await shellRun(this.processes, prepared.launch, target, context.signal, () => this.track(prepared, workspaceId), (channel, chunk) =>
          tools.output(context, channel, chunk));
        return { ok: result.code === 0, text: result.stdout + (result.stderr ? '\n' + result.stderr : ''), value: result };
      }, [{ kind: 'operation', value: ruleKey, label: target + '\n' + command }]);
    }));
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
