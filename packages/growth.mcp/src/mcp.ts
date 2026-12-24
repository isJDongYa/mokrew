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
import { setOptionalField, optionalField, omitUndefined, strings, stringFields, isObject, isList } from '@mokrew/contracts/field-values';
import { rejectIfAborted } from '@mokrew/contracts/diagnostics';
import { randomUUID } from 'node:crypto';
import { ProtocolError, SdkErrorCode, SdkHttpError, type ElicitResult } from '@modelcontextprotocol/client';
import type { FileEnvironment, ManagedCredentialEnvironment, NetworkEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { Operations } from '@mokrew/contracts/operations';
import { decodeJson, obj, str, type Obj } from '@mokrew/contracts/json-values';
import { digest } from '@mokrew/trait';
import { errorText, record, string, type State, type ToolResult } from '@mokrew/contracts/schema';
import { StaleToolError, UncertainToolError, type ToolContext } from '@mokrew/contracts/tool';
import type { Store } from '@mokrew/storage';
import type { Resources } from '@mokrew/growth.resources/resources';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { checkedId, checkedUrl, checkRegistrationArgs, configuration, expand, importEntries, type McpServer } from './configuration.js';
import { definitions, outputContent, validator, verify, type Definition } from './catalogue.js';
import { connect, secretHeaders, type AuthChallenge, type Connection } from './connection.js';
import { McpOAuth } from './oauth.js';

export type { McpServer } from './configuration.js';
export type ServerStatus = 'disabled' | 'approval-required' | 'disconnected' | 'connecting' | 'ready' | 'needs-authentication' | 'failed';

export interface Interaction {
  id: string;
  server: string;
  sessionId: string;
  callId?: string;
  kind: 'form' | 'url';
  message: string;
  schema?: Obj;
  url?: string;
}

interface Instance {
  registration: McpServer;
  status: ServerStatus;
  lifetime: AbortController;
  connection?: Connection;
  job?: Promise<Instance>;
  tools: Definition[];
  rejected: { name: string; error: string }[];
  valid: boolean;
  expires: number;
  changed: number;
  error?: string;
  challenge?: AuthChallenge;
  authentication?: boolean;
  retryAt: number;
  failures: number;
  lastUsed: number;
  stderr?: string;
  queue: Promise<unknown>;
  inputContext?: ToolContext;
}

export interface KnownTool { instance: Instance; definition: Definition; readOnly: boolean }

interface Services {
  tools: Pick<ToolKit, 'register' | 'scope' | 'output'>;
  resources: Pick<Resources, 'create'>;
  credentials: ManagedCredentialEnvironment;
  network: NetworkEnvironment;
  processes: Pick<ProcessEnvironment, 'openPipe'>;
  files: Pick<FileEnvironment, 'readFileSync'>;
  version: string;
}

function isElicitContent(value: Obj): value is NonNullable<ElicitResult['content']> {
  return Object.values(value).every(item => typeof item === 'string' || typeof item === 'boolean'
    || typeof item === 'number' && Number.isFinite(item) || strings(item));
}

function fixedStatus(config: McpServer): ServerStatus | undefined {
  if (config.enabled === false) return 'disabled';
  if (config.transport === 'stdio' && config.startApproved !== true) return 'approval-required';
  return undefined;
}

function credentialIds(config: McpServer): string[] {
  return [config.secret, config.oauthRef, ...Object.values(config.headers ?? {}), ...Object.values(config.environment ?? {})]
    .filter((value): value is string => Boolean(value));
}

export class Mcp {
  private readonly instances = new Map<string, Instance>();
  private warming: Promise<void> | undefined;
  private readonly listeners = new Set<() => void>();
  private readonly interactions = new Map<string, { view: Interaction; finish(result: ElicitResult): void }>();
  private readonly closing = new AbortController();
  private readonly oauth: McpOAuth;
  private readonly reap: NodeJS.Timeout;

  constructor(private readonly store: Store, readonly services: Services) {
    this.oauth = new McpOAuth(services.network, services.credentials);
    this.reap = setInterval(() => {
      for (const instance of this.instances.values()) {
        if (!instance.job && !instance.inputContext && Date.now() - instance.lastUsed > 10 * 60_000) void this.retire(instance);
      }
    }, 60_000);
    this.reap.unref();
  }

  subscribe(listener: () => void) {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener) };
  }
  private emit() { for (const listener of this.listeners) listener() }
  inputs(): Interaction[] { return [...this.interactions.values()].map(item => item.view) }
  private servers(): McpServer[] { return this.store.read().mcpServers ?? [] }
  private instance(config: McpServer): Instance | undefined {
    const instance = this.instances.get(config.id);
    return instance?.registration.revision === config.revision ? instance : undefined;
  }
  private registered(id: string): McpServer | undefined {
    return this.servers().find(item => item.id === id);
  }
  server(value: unknown): McpServer {
    const found = this.registered(checkedId(value));
    if (!found) throw new Error('找不到该 MCP 服务');
    return found;
  }

  view(config: McpServer) {
    const instance = this.instance(config);
    const { id, title, transport, version, url, command, args, cwd, enabled, timeout, oauth, oauthClientId,
      includeTools, excludeTools, readOnlyTools } = config;
    const status: ServerStatus = fixedStatus(config) ?? instance?.status ?? 'disconnected';
    const displayUrl = url && this.redact(config, url);
    const displayArgs = args?.map(value => this.redact(config, value));
    return omitUndefined({ id, title, transport, version, url: displayUrl, command, args: displayArgs, cwd, revision: digest(config.revision),
      enabled: enabled !== false, timeout, oauth, oauthClientId, includeTools, excludeTools, readOnlyTools,
      headerNames: Object.keys(config.headers ?? {}), envNames: Object.keys(config.environment ?? {}),
      hasCredential: Boolean(config.secret || config.oauthRef || Object.keys(config.headers ?? {}).length),
      status,
      protocol: instance?.connection?.client.getNegotiatedProtocolVersion(),
      capabilities: instance?.connection?.client.getServerCapabilities(),
      tools: instance?.valid ? instance.tools.filter(item => this.toolEnabled(config, item.remote.name)).length : 0,
      unavailableTools: instance?.rejected ?? [], error: instance?.error,
    });
  }

  list() {
    return this.servers().map(item => this.view(item)).sort((a, b) => a.id.localeCompare(b.id));
  }

  configure(data: Obj) {
    checkRegistrationArgs(data);
    const id = checkedId(data.id);
    const previous = this.registered(id);
    if (data.revision !== undefined && (!previous || digest(previous.revision) !== data.revision)) {
      throw new StaleToolError('MCP 服务配置已变化，请重新查看后操作');
    }
    if ((data.createOnly === true && previous) || (data.editOnly === true && !previous)) {
      throw new Error(previous ? '该 MCP 服务 ID 已存在' : '找不到该 MCP 服务');
    }
    const next = data.remove === true ? undefined : configuration(data, id, this.services.credentials, previous);
    this.store.write(state => {
      state.mcpServers = (state.mcpServers ?? []).filter(item => item.id !== id);
      if (next) state.mcpServers.push(next);
    });
    this.validateConnections();
    if (previous) this.clearUnusedCredentials([previous]);
    if (next && !fixedStatus(next)) this.warmAfterChange();
    return this.list();
  }

  import(data: Obj) {
    checkRegistrationArgs(data);
    const rows = importEntries(data.config);
    const ids = new Set<string>();
    const changes = rows.map(row => {
      const id = checkedId(row.id);
      if (ids.has(id)) throw new Error('配置内存在重复的 MCP 服务 ID ' + id);
      ids.add(id);
      return { row, id, existing: this.registered(id) };
    });
    if (data.apply !== true) return changes.map(({ row, id, existing }) => {
      const preview = configuration(row, id, { put: () => 'preview', get: () => '' });
      return { id, title: preview.title, transport: preview.transport, url: preview.url,
        command: preview.command, args: preview.args, existing: Boolean(existing) };
    });
    if (changes.some(item => item.existing) && data.replace !== true) throw new Error('导入包含已有服务，请先确认替换');
    const servers = changes.map(({ row, id, existing }) => configuration(row, id, this.services.credentials, existing));
    this.store.write(state => {
      state.mcpServers = [...(state.mcpServers ?? []).filter(item => !ids.has(item.id)), ...servers];
    });
    this.validateConnections();
    this.clearUnusedCredentials(changes.flatMap(item => item.existing ? [item.existing] : []));
    this.warmAfterChange();
    return this.list();
  }

  private clearUnusedCredentials(previous: McpServer[]) {
    const live = new Set([...this.servers().flatMap(credentialIds), ...this.store.read().providers.map(provider => provider.secret)]);
    for (const reference of new Set(previous.flatMap(credentialIds))) {
      if (live.has(reference)) continue;
      try { this.services.credentials.remove(reference) } catch { /* The connection has already been saved. */ }
    }
  }

  configurations(value: unknown): McpServer[] {
    if (!isList(value)) throw new Error('MCP 设置需要服务数组');
    const seen = new Set<string>();
    return value.map(item => {
      const data = record(item, 'MCP 设置');
      const id = checkedId(data.id);
      if (seen.has(id)) throw new Error('MCP 服务 ID 重复 ' + id);
      seen.add(id);
      return configuration({ ...data, confirmStart: false }, id, this.services.credentials, this.registered(id));
    });
  }

  writeConfigurations(state: State, configurations?: McpServer[]) {
    if (configurations) state.mcpServers = configurations;
    return (state.mcpServers ?? []).map(item => this.view(item));
  }

  validateConnections(): void {
    for (const instance of this.instances.values()) if (!this.current(instance)) void this.retire(instance);
    this.emit();
  }

  private current(instance: Instance): boolean {
    return this.instances.get(instance.registration.id) === instance && !instance.lifetime.signal.aborted
      && this.serverStillCurrent(instance.registration);
  }

  private async retire(instance: Instance) {
    if (this.instances.get(instance.registration.id) === instance) this.instances.delete(instance.registration.id);
    const connection = instance.connection;
    delete instance.connection;
    instance.lifetime.abort(new Error('MCP 连接已更新或关闭'));
    await Promise.allSettled([connection?.close(), instance.job]);
  }

  private redact(config: McpServer, message: string): string {
    const refs = [config.secret, ...Object.values(config.headers ?? {}), ...Object.values(config.environment ?? {})];
    for (const reference of refs) {
      if (!reference) continue;
      try {
        const value = expand(this.services.credentials.get(reference));
        if (value.length >= 4) message = message.replaceAll(value, '•••');
      } catch { /* Missing credentials are reported at connection time. */ }
    }
    try {
      const token = this.oauth.token(config);
      if (token && token.length >= 4) message = message.replaceAll(token, '•••');
    } catch { /* Missing OAuth credentials are reported at connection time. */ }
    return message;
  }

  private redactValue(config: McpServer, value: unknown): unknown {
    if (typeof value === 'string') return this.redact(config, value);
    if (isList(value)) return value.map(item => this.redactValue(config, item));
    if (isObject(value)) return Object.fromEntries(Object.entries(value)
      .map(([key, item]) => [this.redact(config, key), this.redactValue(config, item)]));
    return value;
  }

  private failed(instance: Instance, error: unknown): void {
    if (!this.current(instance)) return;
    instance.status = instance.authentication ? 'needs-authentication' : 'failed';
    instance.error = [this.redact(instance.registration, errorText(error)), instance.stderr?.trim()].filter(Boolean).join('\n');
    instance.valid = false;
    instance.failures += 1;
    instance.retryAt = Date.now() + Math.min(30_000, 1000 * 2 ** Math.min(instance.failures - 1, 5));
    this.emit();
  }

  private async establish(instance: Instance) {
    const start = () => connect(instance.registration, {
      network: this.services.network, credentials: this.services.credentials, processes: this.services.processes,
      version: this.services.version,
      signal: AbortSignal.any([this.closing.signal, instance.lifetime.signal]), token: () => this.oauth.token(instance.registration),
      challenged: details => { instance.challenge = details; instance.authentication = true },
      changed: () => {
        if (!this.current(instance)) return;
        instance.changed += 1;
        instance.valid = false;
        this.emit();
        if (instance.connection) void this.ensure(instance.registration).catch(() => {});
      },
      closed: () => {
        if (!this.current(instance)) return;
        delete instance.connection;
        instance.status = 'disconnected';
        instance.valid = false;
        this.emit();
        setTimeout(() => {
          if (this.current(instance) && !instance.connection) void this.ensure(instance.registration).catch(() => {});
        }, 1000).unref();
      },
      stderr: text => { instance.stderr = ((instance.stderr ?? '') + this.redact(instance.registration, text)).slice(-1600) },
      input: (params, signal) => this.input(instance, params, signal),
    });
    let connection: Connection;
    try { connection = await start() }
    catch (error) {
      if (!instance.authentication || !instance.registration.oauthRef || !this.current(instance)) throw error;
      const signal = AbortSignal.any([this.closing.signal, instance.lifetime.signal, AbortSignal.timeout(12_000)]);
      const refreshed = await this.oauth.refresh(instance.registration, instance.challenge ?? {}, signal);
      if (!refreshed) throw error;
      instance.registration = this.saveOAuth(instance.registration, refreshed, false);
      if (!this.current(instance)) throw error;
      instance.authentication = false;
      connection = await start();
    }
    if (!this.current(instance)) {
      await connection.close();
      throw new StaleToolError('MCP 服务配置已变化');
    }
    instance.connection = connection;
    instance.authentication = false;
  }

  private async refresh(instance: Instance) {
    const stamp = instance.changed;
    if (!instance.connection) await this.establish(instance);
    if (!instance.connection) throw new Error('MCP 服务未连接');
    const { client } = instance.connection;
    const result = client.getServerCapabilities()?.tools
      ? await client.listTools(undefined, { signal: instance.lifetime.signal, timeout: instance.registration.timeout ?? 12_000,
        cacheMode: 'refresh' })
      : { tools: [], ttlMs: undefined };
    if (!this.current(instance)) throw new StaleToolError('MCP 服务配置已变化');
    const compiled = definitions(instance.registration.id, instance.registration.title ?? instance.registration.id, result.tools);
    instance.tools = compiled.tools;
    instance.rejected = compiled.rejected;
    instance.valid = stamp === instance.changed;
    instance.status = 'ready';
    delete instance.error;
    instance.failures = 0;
    instance.retryAt = 0;
    instance.expires = Date.now() + (typeof result.ttlMs === 'number' ? Math.min(result.ttlMs, 300_000) : 60_000);
    this.emit();
    return instance;
  }

  private async ensure(config: McpServer, force = false): Promise<Instance> {
    this.closing.signal.throwIfAborted();
    if (fixedStatus(config)) throw new Error(fixedStatus(config) === 'disabled' ? 'MCP 服务已停用' : '请在 MCP 设置中确认本机启动命令');
    let instance = this.instance(config);
    if (!instance) {
      const previous = this.instances.get(config.id);
      if (previous) void this.retire(previous);
      instance = { registration: config, status: 'disconnected',
        lifetime: new AbortController(), tools: [], rejected: [], valid: false, expires: 0, changed: 0,
        retryAt: 0, failures: 0, lastUsed: Date.now(), queue: Promise.resolve() };
      this.instances.set(config.id, instance);
    }
    const active = instance;
    active.lastUsed = Date.now();
    if (active.job) return active.job;
    if (!force && active.valid && active.expires > Date.now() && active.status === 'ready') return active;
    if (!force && active.retryAt > Date.now()) throw new Error(active.error ?? 'MCP 服务暂时不可连接');
    if (!active.connection) { active.status = 'connecting'; this.emit() }
    active.job = this.refresh(active).catch(async (error: unknown) => {
      this.failed(active, error);
      const connection = active.connection;
      delete active.connection;
      if (connection) await connection.close().catch(() => {});
      if (error instanceof StaleToolError) throw error;
      throw new Error(this.redact(active.registration, errorText(error)), { cause: error });
    }).finally(() => { delete active.job });
    return active.job;
  }

  warm(): Promise<void> {
    if (this.closing.signal.aborted) return Promise.resolve();
    if (this.warming) return this.warming;
    const queue = this.servers().filter(item => !fixedStatus(item));
    if (!queue.length) return Promise.resolve();
    const workers = Array.from({ length: Math.min(4, queue.length) }, async () => {
      for (let item = queue.shift(); item && !this.closing.signal.aborted; item = queue.shift()) {
        if (this.serverStillCurrent(item)) await this.ensure(item).catch(() => {});
      }
    });
    return this.warming = Promise.all(workers).then(() => undefined).finally(() => { this.warming = undefined });
  }

  private warmAfterChange() {
    // A config edit may arrive while the previous connection is warming up.
    if (this.warming) void this.warming.then(() => this.warm());
    else void this.warm();
  }

  private serverStillCurrent(config: McpServer) {
    const current = this.registered(config.id);
    return current !== undefined && current.revision === config.revision;
  }

  async test(data: Obj, signal: AbortSignal) {
    checkRegistrationArgs(data);
    const config = this.server(data.id);
    const prior = this.instance(config);
    if (data.reconnect === true && prior) await this.retire(prior);
    if (!this.serverStillCurrent(config)) throw new StaleToolError('MCP 服务配置已变化，请重新测试');
    const connected = await this.waitFor(this.ensure(config, true), signal);
    return this.view(connected.registration);
  }

  private waitFor<T>(promise: Promise<T>, signal: AbortSignal): Promise<T> {
    signal.throwIfAborted();
    let stop: () => void;
    return Promise.race([promise, new Promise<never>((_resolve, reject) => {
      stop = () => rejectIfAborted(signal,reject);
      signal.addEventListener('abort', stop, { once: true });
    })]).finally(() => signal.removeEventListener('abort', stop));
  }

  private saveOAuth(config: McpServer, credential: string, newIdentity: boolean): McpServer {
    const actual = this.registered(config.id);
    if (!actual || actual.revision !== config.revision) {
      this.services.credentials.remove(credential);
      throw new StaleToolError('MCP 服务配置已变化，请重新登录');
    }
    const updated = { ...actual, oauthRef: credential,
      revision: newIdentity ? randomUUID() : config.revision };
    setOptionalField(updated, 'readOnlyTools', newIdentity ? undefined : config.readOnlyTools);
    this.store.write(next => {
      next.mcpServers = (next.mcpServers ?? []).map(item => item.id === config.id ? updated : item);
    });
    this.clearUnusedCredentials([actual]);
    if (newIdentity) this.validateConnections();
    return updated;
  }

  async oauthStart(data: Obj, signal: AbortSignal) {
    checkRegistrationArgs(data);
    const config = this.server(data.id);
    if (!config.url || config.oauth === false || secretHeaders(config, this.services.credentials).has('authorization')) {
      throw new Error('此 MCP 服务使用本机配置的认证方式，请先清除固定凭据再登录');
    }
    const address = str(data.callbackAddress) ?? str(decodeJson(this.services.files.readFileSync(this.store.paths.address, 'utf8'),obj).url);
    if (!address) throw new Error('运行端还没有可接收 OAuth 回调的地址');
    const redirect = new URL('/api/mcp/oauth/callback', checkedUrl(address)).href;
    const challenge = this.instance(config)?.challenge ?? {};
    return this.oauth.start(config, redirect, challenge, AbortSignal.any([signal, AbortSignal.timeout(15_000)]));
  }

  async oauthCallback(data: Obj, signal: AbortSignal) {
    const result = await this.oauth.finish(string(data.state, 'OAuth state'), str(data.code), str(data.iss),
      AbortSignal.any([signal, AbortSignal.timeout(15_000)]), config => this.serverStillCurrent(config));
    this.saveOAuth(result.registration, result.credential, true);
    this.warmAfterChange();
    return { ok: true };
  }

  known(): KnownTool[] {
    const tools: KnownTool[] = [];
    for (const config of this.servers()) {
      if (fixedStatus(config)) continue;
      const instance = this.instance(config);
      if (!instance?.valid || instance.status !== 'ready' || !instance.connection) continue;
      for (const definition of instance.tools) {
        const name = definition.remote.name;
        if (!this.toolEnabled(config, name)) continue;
        tools.push({ instance, definition, readOnly: config.readOnlyTools?.includes(name) === true });
      }
    }
    return tools;
  }

  private toolEnabled(config: McpServer, name: string): boolean {
    return !config.excludeTools?.includes(name) && (!config.includeTools || config.includeTools.includes(name));
  }

  catalogue(args: Obj) {
    const config = this.server(args.id);
    return (this.instance(config)?.tools ?? []).map(({ remote, name, description, parameters }) => ({
      name: remote.name, tool: name, description, inputSchema: parameters, enabled: this.toolEnabled(config, remote.name),
      readOnly: config.readOnlyTools?.includes(remote.name) === true, readOnlyHint: remote.annotations?.readOnlyHint === true,
    }));
  }

  private async use<T>(instance: Instance, context: ToolContext, run: (connection: Connection, signal: AbortSignal) => Promise<T>): Promise<T> {
    const signal = AbortSignal.any([instance.lifetime.signal, context.signal]);
    const job = instance.queue.catch(() => {}).then(async () => {
      signal.throwIfAborted();
      if (!this.current(instance) || !instance.connection) throw new StaleToolError('MCP 连接已变化，请重新调用工具');
      instance.lastUsed = Date.now();
      instance.inputContext = context;
      try { return await run(instance.connection, signal) }
      catch (error) {
        const code = error && typeof error === 'object' && 'code' in error ? error.code : undefined;
        if (this.current(instance) && (instance.authentication || /HTTP 404|returned 404|sending message.*404/iu.test(errorText(error)))) {
          const connection = instance.connection;
          delete instance.connection;
          await connection.close().catch(() => {});
          this.failed(instance, error);
        }
        const safe = new Error(this.redact(instance.registration, errorText(error)), { cause: error });
        if (code === SdkErrorCode.RequestTimeout) safe.name = 'TimeoutError';
        throw safe;
      } finally { delete instance.inputContext }
    });
    instance.queue = job;
    return this.waitFor(job, signal);
  }

  async call(tool: KnownTool, input: Obj, context: ToolContext): Promise<ToolResult> {
    const { definition, instance } = tool;
    verify(definition.validate, input);
    let dispatched = false;
    try {
      const result = await this.use<Obj>(instance, context, ({ client }, signal) => {
        if (!instance.valid || !instance.tools.includes(definition)) throw new StaleToolError('MCP 工具目录已变化，请重新调用工具');
        dispatched = true;
        return client.callTool({ name: definition.remote.name, arguments: input }, {
          toolDefinition: definition.remote, signal, timeout: instance.registration.timeout ?? 45_000,
          onprogress: event => this.services.tools.output(context, 'stdout',
            Buffer.from(this.redact(instance.registration, event.message || [event.progress, event.total].filter(item => item !== undefined).join('/')) + '\n')),
        });
      });
      return this.output(result, instance.registration, context);
    } catch (error) {
      const cause = error instanceof Error ? error.cause : undefined;
      const rejected = cause instanceof ProtocolError && [-32600, -32601, -32602].includes(cause.code)
        || cause instanceof SdkHttpError && [400, 401, 403, 404, 405, 415].includes(cause.status);
      if (dispatched && !tool.readOnly && !context.signal.aborted && !rejected && !(error instanceof Error && error.name === 'TimeoutError')) {
        throw new UncertainToolError(errorText(error), { cause: error });
      }
      throw error;
    }
  }

  private output(result: Obj, config: McpServer, context: ToolContext, referenceName?: string): ToolResult {
    const output = outputContent(result, (name, bytes, mime) =>
      this.services.resources.create(name, bytes, this.services.tools.scope(context), mime).id);
    const text = this.redact(config, output.text);
    const value = this.redactValue(config, output.value);
    if (referenceName && text) {
      const material = value === undefined ? text : JSON.stringify(value, null, 2);
      const asset = this.services.resources.create(referenceName + '.txt', Buffer.from(material), this.services.tools.scope(context), 'text/plain');
      return { ok: output.ok, text: 'MCP 资料已保存', resources: [asset.id, ...(output.resources ?? [])] };
    }
    return { ...output, text, value };
  }

  async resource(args: Obj, context: ToolContext, read = false): Promise<ToolResult> {
    const config = this.server(args.server);
    const instance = await this.waitFor(this.ensure(config), context.signal);
    const result = await this.use<Obj>(instance, context, ({ client }, signal) => {
      const options = { signal, timeout: config.timeout ?? 30_000 };
      const pagination = typeof args.cursor === 'string' ? { cursor: args.cursor } : undefined;
      if (read) return client.readResource({ uri: string(args.uri, 'MCP 资源 URI') }, options);
      return args.templates === true ? client.listResourceTemplates(pagination, options) : client.listResources(pagination, options);
    });
    if (!read) {
      const value = this.redactValue(config, result);
      return { ok: true, value, text: JSON.stringify(value) };
    }
    return this.output(obj(result), config, context, !context.callId && args.asReference === true ? config.id + '-resource' : undefined);
  }

  async prompt(args: Obj, context: ToolContext, render = false): Promise<ToolResult> {
    const config = this.server(args.server);
    const instance = await this.waitFor(this.ensure(config), context.signal);
    const result = await this.use<Obj>(instance, context, ({ client }, signal) => {
      const options = { signal, timeout: config.timeout ?? 30_000 };
      if (!render) return client.listPrompts(typeof args.cursor === 'string' ? { cursor: args.cursor } : undefined, options);
      const values = record(args.arguments ?? {}, 'MCP 提示词参数');
      if (!stringFields(values)) throw new Error('MCP 提示词参数必须是字符串');
      return client.getPrompt({ name: string(args.name, 'MCP 提示词名称'), arguments: values }, options);
    });
    if (!render) {
      const value = this.redactValue(config, result);
      return { ok: true, value, text: JSON.stringify(value) };
    }
    return this.output(obj(result), config, context,
      !context.callId && args.asReference === true ? config.id + '-' + string(args.name, 'MCP 提示词名称').replace(/[^\p{L}\p{N}_-]/gu, '_').slice(0, 80) : undefined);
  }

  private async input(instance: Instance, params: unknown, requestSignal: AbortSignal): Promise<ElicitResult> {
    const context = instance.inputContext;
    if (!context || !this.current(instance)) return { action: 'decline' };
    const data = obj(params);
    const id = randomUUID();
    const kind = data.mode === 'url' ? 'url' : 'form';
    const url = kind === 'url' ? checkedUrl(data.url).href : undefined;
    const schema = kind === 'form' ? record(data.requestedSchema, 'MCP 输入定义') : undefined;
    const view: Interaction = { id, server: instance.registration.id, sessionId: context.session.id,
      ...optionalField('callId', context.callId), kind, message: this.redact(instance.registration, String(data.message ?? '')).slice(0, 4000), ...(schema !== undefined && { schema }), ...(url !== undefined && { url }) };
    const signal = AbortSignal.any([requestSignal, context.signal, instance.lifetime.signal]);
    return new Promise(resolve => {
      const abort = () => finish({ action: 'cancel' });
      const finish = (result: ElicitResult) => {
        this.interactions.delete(id);
        signal.removeEventListener('abort', abort);
        this.emit();
        resolve(result);
      };
      if (signal.aborted) { resolve({ action: 'cancel' }); return }
      this.interactions.set(id, { view, finish });
      signal.addEventListener('abort', abort, { once: true });
      this.emit();
    });
  }

  resolveInput(args: Obj) {
    const entry = this.interactions.get(string(args.id, 'MCP 输入请求'));
    if (!entry) throw new Error('MCP 输入请求已结束');
    const action = args.action;
    if (action !== 'accept' && action !== 'decline' && action !== 'cancel') throw new Error('MCP 输入操作无效');
    const content = action === 'accept' && entry.view.schema ? record(args.content ?? {}, 'MCP 输入') : undefined;
    if (content && entry.view.schema) verify(validator(entry.view.schema), content);
    if (content && !isElicitContent(content)) throw new Error('MCP 输入类型无效');
    entry.finish({ action, content });
    return { ok: true };
  }

  async close(): Promise<void> {
    this.closing.abort();
    clearInterval(this.reap);
    this.oauth.close();
    await Promise.allSettled([...this.instances.values()].map(instance => this.retire(instance)));
  }
}

export const mcpOperations = {
  'mcp.list': owner => owner.list(),
  'mcp.configure': (owner, args) => owner.configure(args),
  'mcp.import': (owner, args) => owner.import(args),
  'mcp.test': (owner, args, signal) => owner.test(args, signal),
  'mcp.tools': (owner, args) => owner.catalogue(args),
  'mcp.oauth.start': (owner, args, signal) => owner.oauthStart(args, signal),
  'mcp.oauth.callback': (owner, args, signal) => owner.oauthCallback(args, signal),
  'mcp.input.resolve': (owner, args) => owner.resolveInput(args),
} satisfies Operations<Mcp>;
