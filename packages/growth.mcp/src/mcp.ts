import { createHash, randomUUID } from 'node:crypto';
import type { CredentialEnvironment, NetworkEnvironment } from '@mokrew/contracts/environment';
import { array, obj, str } from '@mokrew/contracts/json-values';
import type { Obj } from '@mokrew/contracts/json-values';
import type { Resources } from '@mokrew/growth.resources/resources';
import { optionalString, record, string } from '@mokrew/contracts/schema';
import type { ToolResult } from '@mokrew/contracts/schema';
import type { Store } from '@mokrew/storage';
import { jsonFrames } from '@mokrew/contracts/streams';
import { tool, validateToolInput } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import type { ToolContext } from '@mokrew/contracts/tool';

type Version = '2026-07-28' | '2025-11-25' | '2025-06-18' | '2025-03-26';
const currentVersion = '2026-07-28';
const supported = new Set<Version>([currentVersion, '2025-11-25', '2025-06-18', '2025-03-26']);
const prefix = 'io.modelcontextprotocol/';
export type McpServer = { id: string; url: string; version: Version; secret?: string };
type Server = McpServer;
type Connection = { version: Version; sessionId?: string };
type ToolAccess = Pick<ToolKit, 'register' | 'scope'>;

function headerValue(value: string): string {
  if (value === value.trim() && /^[\x20-\x7e]*$/u.test(value) && !/^=\?base64\?.*\?=$/u.test(value)) return value;
  return '=?base64?' + Buffer.from(value).toString('base64') + '?=';
}
function toolHeaders(schema: Obj, args: Obj, result: Record<string, string>): void {
  for (const [key, value] of Object.entries(obj(schema.properties))) {
    const property = obj(value);
    const header = property['x-mcp-header'];
    if (typeof header === 'string' && /^[a-zA-Z][a-zA-Z\d-]*$/u.test(header) && args[key] !== undefined) {
      const raw = args[key];
      if (typeof raw !== 'string' && typeof raw !== 'boolean' && typeof raw !== 'number') {
        throw new Error('MCP 请求头参数必须是字符串、数字或布尔值');
      }
      result['Mcp-Param-' + header] = headerValue(String(raw));
    }
    if (property.type === 'object') toolHeaders(property, obj(args[key]), result);
  }
}
function checkedUrl(value: unknown): string {
  const url = new URL(string(value, 'MCP 地址'));
  const local = ['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname);
  if (!(url.protocol === 'https:' || (url.protocol === 'http:' && local)) || url.username || url.password || url.hash) {
    throw new Error('MCP 连接须使用 HTTPS 或本机 HTTP');
  }
  return url.href;
}
function checkedVersion(value: unknown): Version {
  const version = value ?? currentVersion;
  if (!supported.has(version as Version)) throw new Error('MCP 协议版本不受支持');
  return version as Version;
}
function checkedId(value: unknown): string {
  const id = string(value, 'MCP 服务 ID');
  if (!/^[a-zA-Z0-9_-]{1,64}$/u.test(id) || ['__proto__', 'constructor', 'prototype'].includes(id)) throw new Error('MCP 服务 ID 无效');
  return id;
}

export class Mcp {
  private readonly connections = new Map<string, { server: Server; task: Promise<Connection> }>();
  private readonly closing = new AbortController();
  constructor(
    private readonly store: Store,
    private readonly tools: ToolAccess,
    private readonly resources: Pick<Resources, 'create'>,
    private readonly credentials: CredentialEnvironment,
    private readonly network: NetworkEnvironment,
    private readonly version: string,
  ) { this.install() }

  private servers(): Server[] {
    return this.store.read().mcpServers ?? [];
  }
  private publicList(servers: Server[]) { return servers.map(({ secret, ...server }) => ({ ...server, hasCredential: Boolean(secret) })) }
  list() { return this.publicList(this.servers()) }
  writeConfigurations(state: import('@mokrew/contracts/schema').State, configurations?: Server[]) {
    if (configurations) state.mcpServers = configurations;
    return this.publicList(state.mcpServers ?? []);
  }
  configure(data: Obj) {
    const id = checkedId(data.id);
    const previous = this.servers().find(server => server.id === id);
    if (data.remove === true) {
      this.store.write(next => { next.mcpServers = this.servers().filter(server => server.id !== id) });
      this.disconnect(id);
      return this.list();
    }
    const server = this.connectionSettings(data, id, previous);
    this.store.write(next => { next.mcpServers = [...this.servers().filter(server => server.id !== id), server] });
    this.disconnect(id);
    return this.list();
  }
  configurations(value: unknown): Server[] {
    if (!Array.isArray(value)) throw new Error('MCP 设置需要服务数组');
    const seen = new Set<string>();
    return value.map(item => {
      const data = record(item, 'MCP 设置');
      const id = checkedId(data.id);
      if (seen.has(id)) throw new Error('MCP 服务 ID 重复 ' + id);
      seen.add(id);
      return this.connectionSettings(data, id, this.servers().find(server => server.id === id));
    });
  }
  private connectionSettings(data: Obj, id: string, previous?: Server): Server {
    const url = checkedUrl(data.url ?? previous?.url);
    const version = checkedVersion(data.version ?? previous?.version);
    const reference = str(obj(data.token).credentialRef);
    if (reference) this.credentials.get(reference);
    const key = reference ? undefined : optionalString(data.token, 'MCP 凭据');
    if (data.clearCredential === true && (reference || key)) throw new Error('请指定设置或移除凭据');
    const secret = data.clearCredential === true ? undefined
      : reference ?? (key ? this.credentials.put(key) : previous?.url === url ? previous.secret : undefined);
    return { id, url, version, secret };
  }
  validateConnections(): void {
    for (const [id, prior] of this.connections) {
      const current = this.servers().find(server => server.id === id);
      if (!current || current.url !== prior.server.url || current.secret !== prior.server.secret || current.version !== prior.server.version) {
        this.disconnect(id);
      }
    }
  }
  private server(value: unknown): Server {
    const found = this.servers().find(server => server.id === checkedId(value));
    if (!found) throw new Error('MCP 服务未配置');
    return found;
  }
  private headers(server: Server, connection?: Connection) {
    const headers = new Headers({ 'content-type': 'application/json', accept: 'application/json, text/event-stream' });
    if (server.secret) headers.set('authorization', 'Bearer ' + this.credentials.get(server.secret));
    if (connection) headers.set('mcp-protocol-version', connection.version);
    if (connection?.sessionId) headers.set('mcp-session-id', connection.sessionId);
    return headers;
  }
  private async post(server: Server, method: string, params: Obj, signal: AbortSignal,
    connection?: Connection, extraHeaders: Record<string, string> = {}, notification = false) {
    const id = notification ? undefined : randomUUID();
    const headers = this.headers(server, connection);
    if (connection?.version === currentVersion) {
      const name = str(params.name ?? params.uri);
      headers.set('mcp-method', method);
      if (name) headers.set('mcp-name', headerValue(name));
      for (const [key, value] of Object.entries(extraHeaders)) headers.set(key, value);
      params = {
        ...params,
        _meta: { [prefix + 'protocolVersion']: currentVersion, [prefix + 'clientCapabilities']: {},
          [prefix + 'clientInfo']: { name: 'mokrew', version: this.version } },
      };
    }
    const response = await this.network.request(server.url, {
      method: 'POST', headers, redirect: 'error', signal,
      body: JSON.stringify({ jsonrpc: '2.0', id, method, params }),
    });
    if (!response.ok) {
      if (response.status === 404 && connection?.sessionId) this.disconnect(server.id, false);
      await response.body?.cancel();
      throw new Error('MCP 服务 ' + server.id + ' 返回 HTTP ' + response.status);
    }
    if (notification) { await response.body?.cancel(); return { result: {}, sessionId: undefined } }
    for await (const message of jsonFrames(response)) {
      if (message.jsonrpc !== '2.0' || message.id !== id) continue;
      if (message.error) throw new Error('MCP ' + server.id + ' ' + method + ' 失败，错误码 ' + String(obj(message.error).code));
      const result = record(message.result, 'MCP 响应');
      if (result.resultType === 'input_required') throw new Error('此 MCP 操作需要当前客户端未声明的交互能力');
      return { result, sessionId: response.headers.get('mcp-session-id') ?? undefined };
    }
    throw new Error('MCP 响应没有对应的请求结果');
  }

  private async connect(server: Server): Promise<Connection> {
    if (server.version === currentVersion) return { version: currentVersion };
    const previous = this.connections.get(server.id);
    if (previous && previous.server.url === server.url && previous.server.secret === server.secret && previous.server.version === server.version) {
      return previous.task;
    }
    const signal = AbortSignal.any([this.closing.signal, AbortSignal.timeout(6000)]);
    const task = (async () => {
      const hello = await this.post(server, 'initialize', {
        protocolVersion: server.version, capabilities: {}, clientInfo: { name: 'mokrew', version: this.version },
      }, signal);
      const version = checkedVersion(hello.result.protocolVersion);
      if (version === currentVersion) return { version };
      const connection = { version, sessionId: hello.sessionId };
      await this.post(server, 'notifications/initialized', {}, signal, connection, {}, true);
      return connection;
    })();
    this.connections.set(server.id, { server, task });
    void task.catch(() => { if (this.connections.get(server.id)?.task === task) this.connections.delete(server.id) });
    return task;
  }

  private disconnect(id: string, close = true): void {
    const item = this.connections.get(id);
    this.connections.delete(id);
    if (!item || !close) return;
    void item.task.then(connection => this.end(item.server, connection)).catch(() => {});
  }
  private async end(server: Server, connection: Connection): Promise<void> {
    if (!connection.sessionId) return;
    const response = await this.network.request(server.url, { method: 'DELETE', headers: this.headers(server, connection),
      redirect: 'error', signal: AbortSignal.timeout(1200) });
    await response.body?.cancel();
  }
  async close(): Promise<void> {
    this.closing.abort(new Error('MCP Growth 已退出'));
    const connections = [...this.connections.values()];
    this.connections.clear();
    await Promise.allSettled(connections.map(async item => this.end(item.server, await item.task)));
  }
  private async request(server: Server, method: string, params: Obj, signal: AbortSignal, headers?: Record<string, string>) {
    const combined = AbortSignal.any([signal, this.closing.signal, AbortSignal.timeout(45_000)]);
    combined.throwIfAborted();
    const connection = await this.connect(server);
    return (await this.post(server, method, params, combined, connection, headers)).result;
  }
  private async schema(server: Server, name: string, signal: AbortSignal): Promise<Obj> {
    let cursor: string | undefined;
    const seen = new Set<string>();
    for (;;) {
      const result = await this.request(server, 'tools/list', cursor ? { cursor } : {}, signal);
      const match = array(result.tools).map(obj).find(item => item.name === name);
      if (match) return obj(match.inputSchema);
      cursor = str(result.nextCursor);
      if (!cursor || seen.has(cursor) || seen.size >= 20) throw new Error('MCP 目录中没有该工具 ' + name);
      seen.add(cursor);
    }
  }
  private content(result: Obj, context: ToolContext): ToolResult {
    const references: string[] = [];
    const chunks: string[] = [];
    for (const value of array(result.content ?? result.contents)) {
      const item = obj(value);
      const content = item.type === 'resource' ? obj(item.resource) : item;
      if (typeof content.text === 'string') chunks.push(content.text);
      const data = str(content.data ?? content.blob);
      if (data) {
        const mime = str(content.mimeType) ?? 'application/octet-stream';
        const suffix = { 'image/png': '.png', 'image/jpeg': '.jpg', 'image/gif': '.gif', 'image/webp': '.webp' }[mime] ?? '';
        const asset = this.resources.create(str(content.name) ?? 'MCP 结果' + suffix, Buffer.from(data, 'base64'), this.tools.scope(context), mime);
        references.push(asset.id);
      } else if (content.uri && !content.text) chunks.push(String(content.uri));
    }
    if (result.structuredContent) chunks.push(JSON.stringify(result.structuredContent));
    return { ok: result.isError !== true, text: chunks.join('\n') || (!references.length ? JSON.stringify(result) : ''),
      resources: references, value: result.structuredContent };
  }
  private install(): void {
    const text = { type: 'string' };
    const attributes = { server: text, cursor: text };
    const enabled = () => this.servers().length > 0;
    const report = (value: unknown): ToolResult => ({ ok: true, text: JSON.stringify(value), value });
    const directory = (kind: unknown, args: Obj, context: ToolContext) => {
      if (kind !== 'tool' && kind !== 'resource') throw new Error('请选择 MCP 工具目录或资源目录');
      const server = this.server(args.server);
      const method = kind === 'tool' ? 'tools/list' : 'resources/list';
      return { canRetry: true, execute: async () =>
        report(await this.request(server, method, args.cursor ? { cursor: args.cursor } : {}, context.signal)) };
    };
    this.tools.register({ ...tool('mcp_list', '分页列出已配置 MCP 服务中的工具或资源及其描述。',
      { ...attributes, kind: { type: 'string', enum: ['tool', 'resource'] } }, ['server', 'kind'],
      (args, context) => directory(args.kind, args, context), true), enabled });
    this.tools.register(tool('mcp_server_list', '列出本机已登记的 MCP 服务配置和凭据状态。', {}, [],
      () => ({ canRetry: true, execute: () => report(this.list()) }), true));
    this.tools.register(tool('mcp_server_read', '读取指定 MCP 服务的本机连接设置和凭据状态。', { id: text }, ['id'],
      args => ({ canRetry: true, execute: () => report(this.publicList([this.server(args.id)])[0]) }), true));
    const configuration = { id: text, url: text, version: text, credentialRef: text, clearCredential: { type: 'boolean' } };
    for (const intent of ['create', 'edit', 'delete'] as const) {
      const description = { create: '登记一个新的 MCP 连接。', edit: '修改本机 MCP 连接配置并释放旧连接。',
        delete: '删除本机 MCP 服务登记并释放连接。' }[intent];
      this.tools.register(tool('mcp_server_' + intent, description, intent === 'delete' ? { id: text } : configuration,
        intent === 'create' ? ['id', 'url'] : ['id'], args => {
          const id = checkedId(args.id);
          return { canRetry: false, execute: () => {
            const exists = this.servers().some(server => server.id === id);
            if (intent === 'create' ? exists : !exists) throw new Error(intent === 'create' ? 'MCP 服务 ID 已存在' : 'MCP 服务未配置');
            const credentialRef = optionalString(args.credentialRef, 'MCP 凭据引用');
            const saved = this.configure({ id, url: args.url, version: args.version,
              token: credentialRef ? { credentialRef } : undefined, clearCredential: args.clearCredential, remove: intent === 'delete' });
            return report(intent === 'delete' ? { id, removed: true } : saved.find(server => server.id === id));
          } };
        }));
    }
    this.tools.register(tool('mcp_server_test', '连接已登记的 MCP 服务并验证工具目录可读。', { id: text }, ['id'],
      (args, context) => {
        const server = this.server(args.id);
        return { canRetry: true, execute: async () => {
          const value = await this.request(server, 'tools/list', {}, context.signal);
          if (!Array.isArray(value.tools)) throw new Error('MCP 服务未返回有效的工具目录');
          return report({ id: server.id, tools: value.tools.length, nextCursor: str(value.nextCursor) });
        } };
      }, true));
    this.tools.register({ ...tool('mcp_tool_call', '调用用户已配置的 MCP 服务中的工具。先查目录了解工具及参数。', {
      server: text, name: text, arguments: { type: 'object' },
    }, ['server', 'name'], (args, context) => {
      const server = this.server(args.server);
      const name = string(args.name, 'MCP 工具');
      const input = record(args.arguments ?? {}, 'MCP 工具参数');
      const key = createHash('sha256').update(JSON.stringify([server.id, server.url, server.version, server.secret, name, input])).digest('hex');
      return { canRetry: false, approvalTargets: [{ kind: 'operation', value: key, label: server.id + ' · ' + name }], execute: async () => {
        const headers: Record<string, string> = {};
        const schema = await this.schema(server, name, context.signal);
        validateToolInput(input, schema);
        if (server.version === currentVersion) toolHeaders(schema, input, headers);
        const value = await this.request(server, 'tools/call', { name, arguments: input }, context.signal, headers);
        return this.content(value, context);
      } };
    }), enabled });
    this.tools.register({ ...tool('mcp_resource_read', '读取用户已配置的 MCP 服务中特定 URI 的资源。', {
      server: text, uri: text,
    }, ['server', 'uri'], (args, context) => {
      const server = this.server(args.server);
      const uri = string(args.uri, 'MCP 资源 URI');
      return { canRetry: true, execute: async () =>
        this.content(await this.request(server, 'resources/read', { uri }, context.signal), context) };
    }, true), enabled });
  }
}

export const mcpOperations = {
  'mcp.list': owner => owner.list(),
  'mcp.configure': (owner, args) => owner.configure(args),
} satisfies import('@mokrew/contracts/operations').Operations<Mcp>;
