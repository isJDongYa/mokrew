import { createHash, randomUUID } from 'node:crypto';
import { hostname } from 'node:os';
import { resolve } from 'node:path';
import type { Catalog } from '@mokrew/contracts/catalog';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { Operations } from '@mokrew/contracts/operations';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import { sessionPermissionMode, string } from '@mokrew/contracts/schema';
import type { ToolResult } from '@mokrew/contracts/schema';
import { sessionOwner, tool, ToolExecutionError } from '@mokrew/contracts/tool';
import type { ToolAvailability, ToolContext } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import type { Environment } from '@mokrew/growth.environment/environment';
import type { CapturedText } from '@mokrew/growth.resources/resources';
import type { Store } from '@mokrew/storage';
import { checkTerminalCommand } from './command-policy.js';
import type { PreparedShell } from './command-policy.js';
import { ExternalTerminals } from './external-connection.js';
import { TerminalSession } from './terminal-session.js';
import type { Presentation, TerminalLocation, TerminalOwner } from './terminal-session.js';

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
const integer = { type: 'integer' };
const commandFields = {
  command: { ...text, description: '当前目标 Shell 的完整命令，支持管道、条件链和多行命令。文件名通配符由 Shell 展开，传给 Git 或 rg 的匹配模式请加引号。' },
  cwd: { ...text, description: '单次命令工作目录。默认采用终端的当前目录或会话工作区。' },
  timeoutMs: { ...integer, minimum: 1, maximum: 2_147_483_647 },
};
type Args = Record<string, unknown>;
type Target = 'internal' | 'external';

function ownerOf(context: ToolContext): TerminalOwner {
  return { sessionId: sessionOwner(context), homeWorkspaceId: context.homeWorkspaceId };
}
function matches(terminal: TerminalSession, owner?: TerminalOwner): boolean {
  return !owner || terminal.owner.sessionId === owner.sessionId && terminal.owner.homeWorkspaceId === owner.homeWorkspaceId;
}
function information(value: unknown): ToolResult {
  return { ok: true, text: JSON.stringify(value), value };
}
function bounded(value: unknown, fallback: number, min: number, max: number, label: string): number {
  if (value === undefined) return fallback;
  if (typeof value !== 'number' || !Number.isInteger(value) || value < min || value > max) throw new Error(label + '无效');
  return value;
}
function presentation(value: unknown): Exclude<Presentation, 'external'> {
  if (value === undefined || value === 'dock') return 'dock';
  if (value === 'window') return 'window';
  throw new Error('内置终端位置无效');
}

export class Terminals {
  private readonly terminals = new Map<string, TerminalSession>();
  private serial = 0;
  private readonly shows = new Map<string, number>();
  private closing = false;
  private readonly stopWatchingPermissions: () => void;
  readonly listeners = new Set<() => void>();
  readonly external: ExternalTerminals;
  readonly host = hostname();

  constructor(readonly tools: Pick<ToolKit, 'path' | 'plan' | 'register' | 'output' | 'capture'>, readonly catalog: Pick<Catalog, 'workspace'>,
    private readonly files: FileEnvironment, private readonly processes: ProcessEnvironment,
    private readonly environment: Pick<Environment, 'prepareShell' | 'track'>,
    readonly context: (args: Args, signal: AbortSignal) => ToolContext,
    private readonly probe: ProcessEnvironment['probeCommand'], store: Store) {
    this.external = new ExternalTerminals(processes, store, () => this.emit());
    const restrict = () => {
      const guarded = [...this.terminals.values()].filter(item => item.runningPermission && item.owner.sessionId && item.active);
      if (!guarded.length) return;
      const sessions = new Map(store.read().sessions.map(session => [session.id, session]));
      for (const item of guarded) {
        const session = sessions.get(item.owner.sessionId!);
        const mode = session && sessionPermissionMode(session);
        if (!session || session.archive || mode === 'read-only' || mode === 'approval' && item.runningPermission === 'full') {
          item.interrupt(item.describe().runId);
        }
      }
    };
    store.listeners.add(restrict);
    this.stopWatchingPermissions = () => { store.listeners.delete(restrict) };
    tools.register(tool('terminal_run',
      '在当前运行端执行一次性 Shell 命令。只读模式拦截不可验证的命令，授权模式请求授权，完全模式将无法解析的原命令交给 Shell。所有模式拦截明确禁止的命令。',
      commandFields, ['command'], (args, context) => this.prepareRun(args, context), 'per-call'));
    this.registerTerminalTools();
  }

  private async prepareRun(args: Args, context: ToolContext, terminal?: TerminalSession) {
    const command = string(args.command, '终端命令');
    if (command.length > 128_000 || command.includes('\0')) throw new Error('命令超出可检查的长度或包含空字符');
    const workspace = this.workspace(context);
    await terminal?.waitUntilReady(context.signal);
    const cwd = args.cwd ?? terminal?.cwd ?? workspace?.path;
    if (cwd === undefined) throw new Error('当前会话没有默认工作目录，请提供实际目录的绝对 cwd');
    const path = this.tools.path(context, terminal && typeof cwd === 'string' ? resolve(terminal.cwd, cwd) : cwd);
    if (!this.files.statSync(path).isDirectory()) throw new Error('工作目录不可用');
    const timeout = args.timeoutMs === undefined ? undefined : bounded(args.timeoutMs, 1, 1, 2_147_483_647, 'timeoutMs');
    const wait = terminal ? bounded(args.waitMs, 900, 0, 5000, 'waitMs') : 0;
    const prepared = terminal ? { ...terminal.prepared, launch: terminal.prepared.forCommand(command) }
      : await this.environment.prepareShell(context.session.workspaceId, command, context.signal);
    const revision = terminal?.revision;
    const check = await checkTerminalCommand(this.files, this.processes, this.probe, context, prepared, command, path, workspace?.path ?? path,
      { id: terminal?.id, connection: terminal?.location.connectionId,
        label: terminal && this.host + ' · ' + this.label(terminal, context) });
    const plan = this.tools.plan(context, check.readOnly, async () => {
      if (!terminal) return this.runOnce(prepared, check.launch, path, timeout, context);
      if (this.terminals.get(terminal.id) !== terminal || terminal.closed || terminal.revision !== revision || !terminal.idle) {
        throw new Error('目标终端在检查后发生变化，请重新读取终端状态');
      }
      if (terminal.location.presentation === 'external') {
        this.external.require(terminal.location.connectionId);
        if (!this.external.attached(terminal.id)) throw new Error('外部终端窗口已断开，请先重新打开窗口');
      }
      const run = terminal.startRun(check.launch, path, command, this.tools.capture(context, 'terminal-' + terminal.id + '.txt'), {
        readOnly: check.readOnly, timeout,
        permission: context.callId && !check.readOnly ? sessionPermissionMode(context.session) : undefined,
      });
      try { return await terminal.runResult(run.id, wait, context.signal, context.onTerminalCompletion) }
      catch (error) {
        if (context.signal.aborted && terminal.active && terminal.describe().runId === run.id) terminal.interrupt(run.id);
        throw error;
      }
    }, check.approvals);
    return { ...plan, confirmOnce: check.confirmOnce };
  }

  private async runOnce(prepared: PreparedShell, launch: ShellLaunch, cwd: string, timeout: number | undefined, context: ToolContext) {
    const signal = timeout === undefined ? context.signal : AbortSignal.any([context.signal, AbortSignal.timeout(timeout)]);
    const track = launch.path === prepared.launch.path ? () => this.track(prepared, context.session.workspaceId) : undefined;
    const streams = { stdout: this.tools.capture(context, 'stdout.txt'), stderr: this.tools.capture(context, 'stderr.txt') };
    try {
      const exit = await shellRun(this.processes, launch, cwd, signal, track, (channel, chunk) => {
        streams[channel].write(chunk);
        this.tools.output(context, channel, chunk);
      });
      return commandOutput(streams.stdout.finish(), streams.stderr.finish(), exit);
    } catch (error) {
      try {
        if (signal.aborted) throw new ToolExecutionError(error, commandOutput(streams.stdout.finish(), streams.stderr.finish(), undefined));
        throw error;
      } finally {
        streams.stdout.discard();
        streams.stderr.discard();
      }
    }
  }

  private registerTerminalTools(): void {
    const internal = (ctx?: ToolAvailability) => !ctx?.entry || ctx.entry === 'desktop' || ctx.entry === 'web';
    const connected = () => Boolean(this.external.connection);
    const connection = { connectionId: text };
    const id = { id: text };
    const targets = { cwd: commandFields.cwd, placement: { ...text, enum: ['dock', 'window'] } };
    const presentationChoice = { ...text, enum: ['window', 'tab', 'pane'] };
    const wait = { waitMs: { ...integer, minimum: 0, maximum: 5000 } };
    const register = (name: string, description: string, fields: Args, required: string[], prepare: Parameters<typeof tool>[4],
      readOnly: Parameters<typeof tool>[5], enabled: NonNullable<Parameters<typeof this.tools.register>[0]['enabled']>) =>
      this.tools.register({ ...tool(name, description, fields, required, prepare, readOnly), enabled });
    register('external_terminal_connect', '探测当前运行端的外部终端应用并等待用户确认接入。', { application: text }, [],
      (args, context) => this.tools.plan(context, true, async () => {
        const grant = await this.external.connect(args.application, ownerOf(context), context.signal);
        return information({ connectionId: grant.id, application: grant.application.name, host: this.host,
          placements: grant.application.placements });
      }), true, () => !connected() && !this.external.connecting && this.external.available);

    for (const kind of ['internal', 'external'] as const) {
      const name = kind === 'internal' ? '工作台终端' : '外部终端';
      const enabled = kind === 'internal' ? internal : connected;
      const select = kind === 'internal' ? id : { ...connection, ...id };
      const required = kind === 'internal' ? ['id'] : ['connectionId', 'id'];
      const prefix = kind + '_terminal_';
      register(prefix + 'list', '列出当前会话的' + name + '、窗口位置、Shell 和运行状态。', {}, [],
        (_args, context) => this.tools.plan(context, true, () => information({
          host: this.host, ...(kind === 'external' ? { connection: this.external.status().connection } : {}),
          terminals: this.list(ownerOf(context), kind).map(({ data: _data, ...item }) => item),
        })), true, enabled);
      register(prefix + 'open', '新建' + name + '。通过返回的 ID 执行、读取或控制。', kind === 'internal' ? targets
        : { ...connection, cwd: commandFields.cwd, placement: presentationChoice, windowId: text },
        kind === 'internal' ? [] : ['connectionId'], (args, context) => this.tools.plan(context, false, async () => {
          if (kind === 'external') return information(await this.openExternal(args, context));
          return information(await this.start(args, context, true));
        }), false, enabled);
      register(prefix + 'run', '在选中的' + name + '内执行完整命令。长任务可使用 runId 读取。', { ...select, ...commandFields, ...wait },
        [...required, 'command'], async (args, context) => {
          const terminal = this.target(kind, args, context);
          try { return await this.prepareRun(args, context, terminal) }
          catch (error) {
            const summary = { id: terminal.id, number: terminal.location.number, cwd: typeof args.cwd === 'string'
              ? resolve(terminal.cwd, args.cwd) : terminal.cwd };
            throw new ToolExecutionError(error, { ok: false, text: '', value: summary, summary });
          }
        }, 'per-call', enabled);
      register(prefix + 'read', '读取' + name + '的屏幕、回滚记录或 runId 对应命令的输出。完整大输出用 file_read 分页。',
        { ...select, ...wait, runId: text, view: { ...text, enum: ['screen', 'history'] }, lines: { ...integer, minimum: 1, maximum: 1000 } },
        required, (args, context) => {
          const terminal = this.target(kind, args, context);
          return this.tools.plan(context, true, async () => {
            this.target(kind, args, context);
            if (args.runId !== undefined) return terminal.runResult(string(args.runId, '终端任务'),
              bounded(args.waitMs, 0, 0, 5000, 'waitMs'), context.signal, context.onTerminalCompletion);
            const history = args.view === 'history';
            const body = await terminal.text(history, bounded(args.lines, history ? 100 : terminal.rows, 1, 1000, '行数'));
            const capture = this.tools.capture(context, 'terminal-' + terminal.id + '-' + (history ? 'history' : 'screen') + '.txt');
            capture.write(Buffer.from(body));
            const output = capture.finish();
            return { ok: true, value: this.describe(terminal), text: output.text +
              (output.resource ? '\n完整读取使用 file_read 资源 ' + output.resource.id : ''),
              ...(output.resource ? { resources: [output.resource.id] } : {}) };
          });
        }, true, enabled);
      register(prefix + 'control', '控制' + name + '。interrupt 中断前台任务并保留 Shell，close 结束终端。',
        { ...select, action: { ...text, enum: kind === 'internal' ? ['focus', 'interrupt', 'close'] : ['reattach', 'interrupt', 'close'] },
          runId: text }, [...required, 'action'], (args, context) => this.control(kind, args, context), 'per-call', enabled);
    }
  }

  private label(terminal: TerminalSession, context: ToolContext) {
    const { number, title } = terminal.location;
    return number ? (context.session.promptLanguage === 'en-US' ? 'Terminal ' : '终端 ') + number : title ?? terminal.id;
  }

  private control(kind: Target, args: Args, context: ToolContext) {
    const terminal = this.target(kind, args, context);
    const action = string(args.action, '终端动作');
    const job = terminal.describe().runId;
    const run = args.runId === undefined ? job : string(args.runId, '终端任务');
    if (action === 'interrupt' && run && run !== job) throw new Error('终端任务已结束或已切换');
    const readOnly = action === 'focus' || action === 'interrupt' && run !== undefined;
    const userJob = action === 'interrupt' && !run;
    const confirmOnce = context.callId !== undefined && userJob;
    const approvals = [{ kind: 'operation' as const, value: createHash('sha256')
      .update(JSON.stringify([terminal.id, terminal.revision, action, run])).digest('hex'),
    label: [this.host + ' · ' + this.label(terminal, context), terminal.cwd, action].join('\n') }];
    return { ...this.tools.plan(context, readOnly, async () => {
      this.target(kind, args, context);
      if (action === 'focus' && kind === 'internal') this.show(terminal);
      else if (action === 'interrupt') {
        if (terminal.describe().runId !== job) throw new Error('前台终端任务已变化');
        terminal.interrupt(run);
      } else if (action === 'close') this.closeTerminal(terminal.id, terminal.owner);
      else if (action === 'reattach' && kind === 'external') {
        if (!this.external.attached(terminal.id)) {
          const grant = this.external.require(terminal.location.connectionId);
          await this.external.open(terminal, grant, grant.application.placements[0]!, context.signal);
        }
      } else throw new Error('当前终端不支持此动作');
      return information(this.describe(terminal));
    }, readOnly ? undefined : approvals), confirmOnce };
  }

  private target(kind: Target, args: Args, context: ToolContext): TerminalSession {
    const terminal = this.get(string(args.id, '终端 ID'), ownerOf(context));
    const external = terminal.location.presentation === 'external';
    if (external !== (kind === 'external')) throw new Error('目标终端与当前工具不匹配');
    if (external && this.external.require(args.connectionId).id !== terminal.location.connectionId) throw new Error('终端不属于当前连接');
    return terminal;
  }
  private track(prepared: PreparedShell, workspaceId?: string): () => void {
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
  snapshot() { return { terminals: this.snapshotTerminals(), externalTerminal: this.external.status() } }
  private snapshotTerminals() {
    return [...this.terminals.values()].filter(item => !item.closed).map(item => this.describe(item));
  }
  private emit(): void { for (const listener of this.listeners) listener() }
  private get(id: string, owner?: TerminalOwner): TerminalSession {
    const item = this.terminals.get(id);
    if (!item || item.closed) throw new Error('终端已关闭');
    if (!matches(item, owner)) throw new Error('终端不属于当前会话');
    return item;
  }
  private describe(item: TerminalSession) {
    return { ...item.describe(), host: this.host, attached: this.external.attached(item.id), show: this.shows.get(item.id) };
  }
  list(owner?: TerminalOwner, kind?: Target) {
    return [...this.terminals.values()].filter(item => !item.closed && matches(item, owner) && (
      !kind || (kind === 'internal' ? item.location.presentation !== 'external'
        : item.location.presentation === 'external' && item.location.connectionId === this.external.connection?.id)))
      .map(item => ({ ...this.describe(item), data: item.transcript().data }));
  }
  read(id: string, owner?: TerminalOwner) {
    const item = this.get(id, owner);
    return { ...this.describe(item), data: item.transcript().data };
  }
  private show(item: TerminalSession): void {
    this.shows.set(item.id, ++this.serial);
    this.emit();
  }
  present(id: string, format: unknown, owner?: TerminalOwner) {
    const item = this.get(id, owner);
    if (item.location.presentation === 'external') throw new Error('此终端在外部窗口显示');
    item.location = { ...item.location, presentation: presentation(format) };
    this.show(item);
    return this.describe(item);
  }
  private async newTerminal(args: Args, context: ToolContext, location: TerminalLocation): Promise<TerminalSession> {
    if (this.closing) throw new Error('运行端正在退出');
    const workspace = this.workspace(context);
    const cwd = this.tools.path(context, args.cwd ?? workspace?.path);
    if (!this.files.statSync(cwd).isDirectory()) throw new Error('工作目录不可用');
    const workspaceId = context.session.workspaceId ?? context.homeWorkspaceId;
    const prepared = await this.environment.prepareShell(workspaceId, undefined, context.signal);
    const kind = prepared.shell.shell;
    if (!kind) throw new Error('未能识别终端 Shell');
    if (kind === 'cmd' && cwd.startsWith('\\\\')) throw new Error('CMD 工作目录需要本地驱动器路径');
    context.signal.throwIfAborted();
    const owner = ownerOf(context);
    // Start at the current panel size so the first prompt also wraps correctly.
    const peer = location.presentation === 'dock' ? [...this.terminals.values()].findLast(item =>
      !item.closed && item.location.presentation === 'dock' && matches(item, owner)) : undefined;
    const shell = await this.processes.openShellTerminal(prepared.launch, kind, cwd, peer?.columns, peer?.rows);
    if (this.closing || context.signal.aborted) {
      shell.pty.onExit(shell.dispose);
      shell.pty.kill();
      context.signal.throwIfAborted();
      throw new Error('运行端正在退出');
    }
    if (location.presentation !== 'external') {
      const peers = [...this.terminals.values()].filter(item => !item.closed && matches(item, owner));
      location.number = 1 + Math.max(0, ...peers.map(item => item.location.number ?? 0));
    }
    const item = new TerminalSession(shell, prepared, owner, context.session.workspaceId, cwd, location, () => this.emit(), path => {
      const real = this.files.realpathSync(path);
      if (!this.files.statSync(real).isDirectory()) throw new Error('终端目录不可用');
      return real;
    });
    const untrack = this.track(prepared, workspaceId);
    item.exitWaiters.add(() => {
      untrack();
      if (item.closed) this.terminals.delete(item.id);
    });
    this.terminals.set(item.id, item);
    this.emit();
    return item;
  }
  async start(args: Args, context: ToolContext, reveal = false) {
    const location = presentation(args.placement);
    const item = await this.newTerminal(args, context, { presentation: location });
    if (reveal || location === 'window') this.show(item);
    return { ...this.describe(item), data: '' };
  }
  async openExternal(args: Args, context: ToolContext) {
    const grant = this.external.require(args.connectionId);
    const placement = args.placement ?? grant.application.placements[0];
    if (placement !== 'window' && placement !== 'tab' && placement !== 'pane' || !grant.application.placements.includes(placement)) {
      throw new Error('外部终端不支持所选的窗口位置');
    }
    const windowId = args.windowId === undefined ? 'mokrew-' + randomUUID() : string(args.windowId, '终端窗口');
    if (args.windowId !== undefined && !this.list(ownerOf(context), 'external').some(item => item.windowId === windowId)) {
      throw new Error('外部窗口不属于当前会话');
    }
    const item = await this.newTerminal(args, context, { presentation: 'external', connectionId: grant.id,
      applicationId: grant.application.id, windowId, title: ['Mokrew', this.workspace(context)?.name, this.host].filter(Boolean).join(' · ') });
    try { await this.external.open(item, grant, placement, context.signal) }
    catch (error) { this.closeTerminal(item.id, item.owner); throw error }
    return this.describe(item);
  }
  write(id: string, value: unknown, owner?: TerminalOwner): void {
    this.writeInput(this.get(id, owner), value);
  }
  resolveExternal(id: string, allow: boolean) {
    const grant = this.external.resolve(id, allow);
    if (grant) {
      for (const item of this.terminals.values()) {
        if (item.location.applicationId === grant.application.id) item.location = { ...item.location, connectionId: grant.id };
      }
      this.emit();
    }
    return this.external.status();
  }
  writeInput(terminal: TerminalSession, value: unknown): void {
    if (typeof value !== 'string' || !value.length || value.length > 128_000) throw new Error('终端输入无效');
    terminal.write(value);
  }
  resize(id: string, cols: unknown, rows: unknown, owner?: TerminalOwner): void {
    this.resizeView(this.get(id, owner), cols, rows);
  }
  resizeView(terminal: TerminalSession, cols: unknown, rows: unknown): void {
    terminal.resize(bounded(cols, terminal.columns, 2, 2000, '列数'), bounded(rows, terminal.rows, 2, 1000, '行数'));
  }
  stop(id: string, owner?: TerminalOwner): void {
    this.get(id, owner).stop();
    this.emit();
  }
  closeTerminal(id: string, owner?: TerminalOwner): void {
    const item = this.get(id, owner);
    this.shows.delete(id);
    this.external.remove(id);
    item.release();
    if (!item.active) this.terminals.delete(id);
    this.emit();
  }
  async close(): Promise<void> {
    this.closing = true;
    this.stopWatchingPermissions();
    this.external.dispose();
    const active = [...this.terminals.values()];
    await Promise.allSettled(active.map(item => new Promise<void>(resolve => {
      if (!item.active) { item.release(); resolve(); return }
      const escalation = setTimeout(() => {
        if (item.active) item.shell.pty.kill('SIGKILL');
        resolve();
      }, 1000);
      item.exitWaiters.add(() => { clearTimeout(escalation); resolve() });
      item.release();
    })));
    this.terminals.clear();
  }
}

function scope(owner: Terminals, args: Args, signal: AbortSignal): TerminalOwner | undefined {
  return args.session === undefined && args.homeWorkspace === undefined ? undefined : ownerOf(owner.context(args, signal));
}

export const terminalOperations = {
  'terminal.list': (owner, args, signal) => owner.list(scope(owner, args, signal), 'internal'),
  'terminal.start': (owner, args, signal) => owner.start(args, owner.context(args, signal)),
  'terminal.read': (owner, args, signal) => owner.read(string(args.id, '终端 ID'), scope(owner, args, signal)),
  'terminal.write': (owner, args, signal) => owner.write(string(args.id, '终端 ID'), args.input, scope(owner, args, signal)),
  'terminal.resize': (owner, args, signal) => owner.resize(string(args.id, '终端 ID'), args.cols, args.rows, scope(owner, args, signal)),
  'terminal.stop': (owner, args, signal) => owner.stop(string(args.id, '终端 ID'), scope(owner, args, signal)),
  'terminal.close': (owner, args, signal) => owner.closeTerminal(string(args.id, '终端 ID'), scope(owner, args, signal)),
  'terminal.present': (owner, args, signal) => owner.present(string(args.id, '终端 ID'), args.placement, scope(owner, args, signal)),
  'terminal.external.status': owner => owner.external.status(true),
  'terminal.external.request': (owner, args, signal) => {
    owner.external.ask(args.application, ownerOf(owner.context(args, signal)));
    return owner.external.status();
  },
  'terminal.external.resolve': (owner, args) => {
    if (typeof args.allow !== 'boolean') throw new Error('连接确认无效');
    return owner.resolveExternal(string(args.id, '连接请求'), args.allow);
  },
  'terminal.external.disconnect': owner => { owner.external.disconnect(); return owner.external.status() },
  'terminal.external.attach': (owner, args) => owner.external.attach(string(args.ticket, '接入凭证')),
  'terminal.external.read': (owner, args) => owner.external.use(string(args.handle, '外部终端会话')).transcript(),
  'terminal.external.write': (owner, args) => owner.writeInput(owner.external.use(string(args.handle, '外部终端会话')), args.input),
  'terminal.external.resize': (owner, args) => owner.resizeView(owner.external.use(string(args.handle, '外部终端会话')), args.cols, args.rows),
  'terminal.external.detach': (owner, args) => owner.external.detach(string(args.handle, '外部终端会话')),
} satisfies Operations<Terminals>;
