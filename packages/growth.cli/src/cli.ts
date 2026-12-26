#!/usr/bin/env node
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
import { readAccountStatus, readRuntimeConnection } from '@mokrew/contracts/action-results';
import { omitUndefined, itemAt, isObject } from '@mokrew/contracts/field-values';
import { choice, finite, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { closeSync, fstatSync, openSync } from 'node:fs';
import { isatty, ReadStream } from 'node:tty';
import { pathToFileURL } from 'node:url';
import { createHash } from 'node:crypto';
import type { AccountStatus } from '@mokrew/contracts/account';
import { sessionInputs } from '@mokrew/workbench/session-ui';
import { selectedSystemPrompt } from '@mokrew/workbench/session-ui';
import { errorText } from '@mokrew/contracts/schema';
import { installation, installedIdentity } from '@mokrew/tree/installation';
import { appVersion } from '@mokrew/tree/startup';
import { connect, connectLocal, dataDirectory } from '@mokrew/tree/transport';
import type { Client } from '@mokrew/tree/transport';
import { runRuntimeService, runSshRuntime, sshAskpass, startService, stopService } from '@mokrew/tree/runtime-service';
import type { RuntimeConnection, RuntimeMode } from '@mokrew/contracts/server';
import { commands, savedApprovals, value } from './commands.js';
import type { Input } from './commands.js';
import { Context } from './context.js';
import { pendingApprovals, progressLabels, safeTerminal, sessionStatus } from './conversation.js';
import type { Result } from './conversation.js';
import { Profile } from './profile.js';
import { connectSsh } from './remote.js';
import { terminalContext } from './terminal-context.js';
import { accountLabel, signIn, signOut } from './account.js';
import { licenseCommand } from './license.js';
import { findCommand, help, usage } from './command-line.js';

type Command = typeof commands[number];

function tuiLauncher(value:unknown):value is {runTui():Promise<void>} {
  return isObject(value)&&typeof value.runTui==='function';
}

function parse(command: Command, args: string[]): Input {
  const positional: string[] = [];
  const flags = new Map<string, string | true>();
  let readFlags = true;
  for (let index = 0; index < args.length; index++) {
    const arg = itemAt(args, index);
    if (readFlags && arg === '--') {
      readFlags = false;
    } else if (readFlags && arg.startsWith('--')) {
      const equal = arg.indexOf('=');
      const name = equal < 0 ? arg.slice(2) : arg.slice(2, equal);
      const option = command.options.find(option => option.name === name);
      if (!option && name !== 'json') throw new Error('未知选项 --' + name);
      if (flags.has(name)) throw new Error('选项重复 --' + name);
      if (option?.value) {
        const text = equal < 0 ? args[++index] : arg.slice(equal + 1);
        if (!text || (equal < 0 && text.startsWith('--'))) throw new Error('--' + name + ' 需要参数');
        flags.set(name, text);
      } else {
        if (equal >= 0) throw new Error('--' + name + ' 无需参数');
        flags.set(name, true);
      }
    } else {
      positional.push(arg);
    }
  }
  const [min, max] = command.arity;
  if (positional.length < min || positional.length > max) throw new Error('用法  ' + usage(command));
  return { positional, flags, json: flags.has('json') };
}

function emit(result: Result, json = false) {
  if (json) process.stdout.write(JSON.stringify(result.data ?? null) + '\n');
  else {
    if (result.text) process.stdout.write(safeTerminal(result.text) + '\n');
    if (result.notice) process.stderr.write(safeTerminal(result.notice) + '\n');
  }
  return result.exit ?? 0;
}

interface RuntimeIdentity {
  pid: number;
  version: string;
  tree: string;
  boot: string;
  state: 'ready';
  mode?: RuntimeMode;
  url?: string;
  directory?: string;
}

const readRuntimeIdentity = reader(shape<RuntimeIdentity>({
  pid: finite, version: text, tree: text, boot: text, state: choice('ready'),
  mode: optional(choice('desktop', 'tui', 'persistent')), url: optional(text), directory: optional(text),
}), 'runtime identity');
const modeLabels: Record<RuntimeMode, string> = { desktop: '随桌面退出', tui: '随 TUI 退出', persistent: '常驻' };
const unavailable = () => new Error('本机运行端未启动，请先运行 mokrew start');

async function status(client: Client, profile: Profile, signal: AbortSignal, target?: RuntimeConnection['target'],
  local?: RuntimeIdentity, accountStatus?: AccountStatus): Promise<Result> {
  const remote = Boolean(target || process.env.MOKREW_RUNTIME_URL);
  const connection = remote ? 'remote' : 'local';
  const endpoint = target ? '远程 · ' + target.host : remote ? '远程' : '本机';
  try {
    const identity = await client.call('runtime.status', {}, signal).then(readRuntimeIdentity);
    const context = await Context.open(client, profile, signal, remote);
    const current = context.modelContext();
    const activity = { inputs: sessionInputs(context.snapshot, context.session).length, ...sessionStatus(context.session, context.snapshot), permission: context.permission() };
    const draftAvailable = context.workspace && (context.session || context.snapshot.available.homeDraftSlots);
    const draft = draftAvailable ? await context.draft() : undefined;
    const composer = draft ? { directive: draft.directive, editing: Boolean(draft.copyFrom), characters: Array.from(draft.body).length,
      references: draft.references.length, version: draft.version } : null;
    const approvals = { pending: pendingApprovals(context.session, context.snapshot).length, saved: savedApprovals(context).length };
    const effort = (selected?: typeof current.selection | null) => {
      const thinking = selected?.thinking;
      return thinking?.level ?? thinking?.mode ?? (thinking?.budget === undefined ? 'default' : String(thinking.budget));
    };
    const { session, workspace } = context;
    const systemPrompt = selectedSystemPrompt(context.snapshot, session, draft?.template);
    const account = target ? accountStatus : context.snapshot.account;
    const url = target ? local?.url : remote ? process.env.MOKREW_RUNTIME_URL : identity.url;
    const runtime = { connection, online: true, pid: identity.pid, tree: identity.tree, boot: identity.boot,
      version: identity.version, mode: identity.mode, url, directory: identity.directory, ...(target && { host: target.host }) };
    const data = {
      ...identity, runtime, workspace: workspace ?? null,
      account: account ? { state: account.state, profile: account.profile } : null,
      session: session ? { id: session.id, name: session.name, ...activity } : { id: null, ...activity },
      provider: current.provider ? { id: current.provider.id, name: current.provider.name } : null,
      selection: current.selection ?? null, systemPrompt, approvals, draft: composer,
    };
    const lines = [
      '会话  ' + (session ? session.name + ' (' + session.id + ')' : '会话首页'),
      '工作区  ' + (workspace ? workspace.name + (workspace.path ? '  ' + workspace.path : '') : '未选择'),
      '运行端  ' + endpoint + ' · 已连接 · PID ' + identity.pid + (identity.mode ? ' · ' + modeLabels[identity.mode] : ''),
      ...(local?.mode ? ['本机服务  ' + modeLabels[local.mode]] : []),
      '系统提示词  ' + systemPrompt.name + (!systemPrompt.available ? ' · 不可用' : systemPrompt.isDefault ? ' · 默认' : ''),
      '执行  ' + progressLabels[activity.state] + (activity.turn ? ' · 第 ' + activity.turn + ' 轮' : '')
        + (activity.queued ? ' · 排队 ' + activity.queued : ''),
      '提供商  ' + (current.provider?.name ?? '未选择'),
      '模型  ' + (current.model?.id ?? '未选择'),
      '思考  ' + (current.model ? effort(current.selection) : '未选择'),
      '权限  ' + activity.permission,
      '授权  待处理 ' + approvals.pending + ' · 已保存 ' + approvals.saved,
      ...(activity.inputs ? ['工具输入  ' + activity.inputs + ' 项待处理 · mk ss in ls'] : []),
      ...(activity.questions ? ['提问  ' + activity.questions + ' 组可回答 · mk que ls'] : []),
      ...(session?.goal ? ['目标  ' + session.goal.status + ' · ' + session.goal.objective.slice(0, 100)] : []),
      '草稿  ' + (composer ? (composer.editing ? '编辑上一轮 · ' : composer.directive ? '^goal · ' : '') + composer.characters + ' 字符 · ' + composer.references + ' 项引用'
        : workspace ? '运行端需更新' : '未选择工作区'),
      '墨伴账号  ' + accountLabel(account),
      ...(url ? ['访问地址  ' + url] : []),
      ...(identity.directory ? ['数据目录  ' + identity.directory] : []),
    ];
    const active = activity.activeModel;
    if (active && (active.providerId !== current.selection?.providerId || active.modelId !== current.selection?.modelId
      || effort(active) !== effort(current.selection))) {
      lines.push('运行中的模型  ' + active.providerId + ' / ' + active.modelId + ' · ' + effort(active));
    }
    return { data, text: lines.join('\n') };
  } finally { await client.close() }
}

async function start(input: Input, signal: AbortSignal) {
  const requested = value(input, 'port');
  const port = requested === undefined ? undefined : Number(requested);
  if (port !== undefined && (!Number.isSafeInteger(port) || port < 0 || port > 65535)) throw new Error('端口号无效');
  const service = await startService(omitUndefined({
    host: value(input, 'host'), port, cert: value(input, 'cert'), key: value(input, 'tls-key'),
  }), signal);
  return emit({ data: service, text: '运行端已就绪 · 常驻\n访问地址  ' + service.url }, input.json);
}

async function runService(): Promise<number> {
  const controller = new AbortController();
  const stop = () => controller.abort(new Error('运行端退出'));
  process.on('SIGINT', stop);
  process.on('SIGTERM', stop);
  try { return await runRuntimeService(controller.signal) }
  finally { process.off('SIGINT', stop); process.off('SIGTERM', stop) }
}

// Windows GUI Electron attaches console output but leaves stdin on the null
// device. Reopen the attached console once for both CLI prompts and the TUI.
// Redirected files and pipes must still reach their original consumers.
function attachConsoleInput(): ReadStream | undefined {
  if (process.platform !== 'win32' || !process.versions.electron || !process.stdout.isTTY || process.stdin.isTTY) return;
  if (!fstatSync(0).isCharacterDevice()) return;
  let fd: number;
  try { fd = openSync('\\\\.\\CONIN$', 'r+') }
  catch { return }
  if (!isatty(fd)) { closeSync(fd); return }
  const input = new ReadStream(fd);
  Object.defineProperty(process, 'stdin', { configurable: true, enumerable: true, value: input });
  return input;
}

async function main(args: string[]): Promise<number> {
  if (args[0] === '--terminal-attach' && args.length === 2) {
    await (await import('./terminal-attach.js')).attachTerminal(itemAt(args, 1));
    return 0;
  }
  const separator = args.indexOf('--');
  const options = separator < 0 ? args : args.slice(0, separator);
  if (!args.length || options.includes('--help') || options.includes('-h')) {
    const helpPath = options.slice(0, options.findIndex(arg => arg === '--help' || arg === '-h'));
    return emit({ data: null, text: help(helpPath) });
  }
  const selected = findCommand(args);
  if (!selected) return emit({ data: null, text: help(args) });
  const input = parse(selected, args.slice(selected.path.length));
  const group = selected.path[0];
  if (group === 'license') return emit(licenseCommand(selected.path, input, dataDirectory()),input.json);
  if (group === 'version') {
    const build = input.flags.has('diagnostic') && installedIdentity().build;
    const version = build ? appVersion + '.' + build : appVersion;
    return emit({ data: version, text: version }, input.json);
  }
  if (group === 'tui') {
    if (input.json || !process.stdin.isTTY || !process.stdout.isTTY) throw new Error('请在交互式终端运行 mokrew tui');
    const path = installation().launcher('tui');
    const launcher:unknown=await import(pathToFileURL(path).href);
    if(!tuiLauncher(launcher))throw new Error('TUI 启动入口无效');
    await launcher.runTui();
    return 0;
  }

  const controller = new AbortController();
  const interrupt = () => controller.abort(new Error('操作已取消'));
  process.on('SIGINT', interrupt);
  process.on('SIGTERM', interrupt);
  try {
    if (group === 'start') return await start(input, controller.signal);
    if (group === 'stop') {
      const stopped = await stopService();
      return emit({ data: { state: 'stopped', stopped }, text: stopped ? '运行端已停止' : '本机运行端未启动' }, input.json);
    }
    const runtimeUrl = process.env.MOKREW_RUNTIME_URL;
    const directory = dataDirectory();
    if (group === 'login' || group === 'logout') {
      const local = await connectLocal(directory);
      if (!local) throw unavailable();
      try {
        const outcome = group === 'login' ? await signIn(local, !input.flags.has('no-browser'), controller.signal)
          : await signOut(local, controller.signal);
        if (input.json && outcome.notice) process.stderr.write(safeTerminal(outcome.notice) + '\n');
        return emit(outcome, input.json);
      } finally { await local.close() }
    }
    const terminal = terminalContext();
    const scope = createHash('sha256').update(terminal).digest('hex');
    if (group === 'connect' || group === 'disconnect') {
      const control = await connectLocal(directory, 'cli', { scope });
      if (!control) throw unavailable();
      try {
        if (group === 'connect') return emit(await connectSsh(control, input.positional[0], input.json, controller.signal), input.json);
        await control.call('runtime.ssh.disconnect', {}, controller.signal);
        return emit({ data: { connection: 'local', online: true }, text: '已切回本机' }, input.json);
      } finally { await control.close() }
    }
    const base = await connect(directory, 'cli', { scope });
    if (!base) throw unavailable();
    const target = runtimeUrl ? undefined : (await base.call('runtime.ssh.status', {}, controller.signal).then(readRuntimeConnection)
      .catch((error: unknown) => {
        if (errorText(error) === '运行端不支持 SSH 连接管理') return undefined;
        throw error;
      }))?.target;
    const account = target && group === 'status'
      ? await base.call('account.status', {}, controller.signal).then(readAccountStatus) : undefined;
    if (target && !target.online) {
      if (group !== 'status') throw new Error('远程 · ' + target.host + ' · 已断线，可重连或运行 mk disc 切回本机');
      return emit({ data: { runtime: { connection: 'remote', host: target.host, online: false },
        account: account ? { state: account.state, profile: account.profile } : null },
        text: '运行端  远程 · ' + target.host + ' · 已断线' + (target.error ? '\n' + target.error : '') +
          '\n墨伴账号  ' + accountLabel(account) }, input.json);
    }
    const profile = new Profile(terminal, target ? 'ssh:' + target.host : runtimeUrl ? new URL(runtimeUrl).origin : undefined);
    const client = target ? await connectLocal(directory, 'cli', { scope, route: target.route }) : base;
    if (!client) throw unavailable();
    if (group === 'status') {
      const local = target ? await base.call('runtime.status', {}, controller.signal).then(readRuntimeIdentity) : undefined;
      return emit(await status(client, profile, controller.signal, target, local, account), input.json);
    }
    try {
      const context = await Context.open(client, profile, controller.signal, Boolean(target || runtimeUrl));
      if (!selected.run) throw new Error('命令缺少执行入口 ' + selected.path.join(' '));
      return emit(await selected.run(context, input), input.json);
    } finally { await client.close() }
  } finally {
    process.removeListener('SIGINT', interrupt);
    process.removeListener('SIGTERM', interrupt);
  }
}

const argv = process.argv.slice(2);
try {
  if (argv[0] === '--runtime-service') process.exitCode = await runService();
  else if (argv[0] === '--ssh-runtime') await runSshRuntime();
  else if (argv[0] === '--ssh-askpass') {
    process.exitCode = await sshAskpass(argv[1] ?? process.env.MOKREW_SSH_ASKPASS_TEXT ?? '');
  }
  else if (argv[0] === '--chrome-native') process.exitCode = await (await import('./chrome-native.js')).chromeNative(argv.slice(1));
  else {
    const input = attachConsoleInput();
    try { process.exitCode = await main(argv) }
    finally { input?.destroy() }
  }
} catch (error) {
  const message = errorText(error);
  const endOfOptions = argv.indexOf('--');
  if ((endOfOptions < 0 ? argv : argv.slice(0, endOfOptions)).includes('--json')) {
    emit({ data: { state: 'failed', error: message } }, true);
  }
  process.stderr.write(safeTerminal(message) + '\n');
  process.exitCode = 1;
}
