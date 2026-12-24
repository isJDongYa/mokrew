import { isList } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { resolve } from 'node:path';
import type { CredentialEnvironment } from '@mokrew/contracts/environment';
import { decodeJson, obj, str, type Obj } from '@mokrew/contracts/json-values';
import { optionalString, record, string } from '@mokrew/contracts/schema';

export const currentVersion = '2026-07-28';
export const legacyVersions = ['2025-11-25', '2025-06-18', '2025-03-26', '2024-11-05'] as const;
export type Version = 'auto' | typeof currentVersion | typeof legacyVersions[number];
export type TransportKind = 'stdio' | 'http' | 'sse';

export interface McpServer {
  id: string;
  // Older stores contain only an ID, HTTP URL, version and optional secret.
  transport?: TransportKind;
  revision?: string;
  title?: string;
  version: Version;
  url?: string;
  command?: string;
  args?: string[];
  cwd?: string;
  environment?: Record<string, string>;
  headers?: Record<string, string>;
  secret?: string;
  oauthRef?: string;
  oauthClientId?: string;
  oauth?: boolean;
  enabled?: boolean;
  startApproved?: boolean;
  timeout?: number;
  includeTools?: string[];
  excludeTools?: string[];
  readOnlyTools?: string[];
}

export type Registration = McpServer & { transport: TransportKind; revision: string };
export function normalize(server: McpServer): Registration {
  return { ...server, transport: server.transport ?? 'http', revision: server.revision ??
    JSON.stringify([server.id, server.url, server.version, server.secret]) };
}

export function migrateRegistrations(servers: McpServer[], workspacePath: (id: string) => string | undefined): McpServer[] | undefined {
  const prior = servers as (McpServer & { workspaceId?: string })[];
  if (!prior.some(item => Object.hasOwn(item, 'workspaceId'))) return;
  const ids = new Set(prior.filter(item => !item.workspaceId).map(item => item.id));
  return prior.map(({ workspaceId, ...server }) => {
    if (!workspaceId) return server;
    let id = server.id;
    for (let number = 2; ids.has(id); number++) {
      const suffix = '-' + number;
      id = server.id.slice(0, 64 - suffix.length) + suffix;
    }
    ids.add(id);
    const root = server.transport === 'stdio' ? workspacePath(workspaceId) : undefined;
    return { ...server, id, cwd: root ? resolve(root, server.cwd ?? '.') : server.cwd, revision: randomUUID(),
      enabled: false, startApproved: false, readOnlyTools: undefined };
  });
}

export function checkRegistrationArgs(data: Obj): void {
  if (['scope', 'workspace', 'workspaceId'].some(key => Object.hasOwn(data, key) && data[key] !== undefined)) {
    throw new Error('MCP 服务统一配置，请移除作用范围参数');
  }
}

export function checkedId(input: unknown): string {
  const id = string(input, 'MCP 服务 ID');
  if (!/^[a-zA-Z0-9_-]{1,64}$/u.test(id) || ['__proto__', 'constructor', 'prototype'].includes(id)) {
    throw new Error('MCP 服务 ID 无效');
  }
  return id;
}

export function checkedUrl(input: unknown): URL {
  const url = new URL(string(input, 'MCP 地址'));
  const local = ['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname);
  if (!(url.protocol === 'https:' || (url.protocol === 'http:' && local)) || url.username || url.password || url.hash) {
    throw new Error('MCP 连接须使用 HTTPS 或本机 HTTP');
  }
  return url;
}

function versionOf(input: unknown): Version {
  const value = input ?? 'auto';
  if (value === 'legacy') return legacyVersions[0];
  if (value === 'auto' || value === currentVersion || legacyVersions.some(item => value === item)) return value as Version;
  throw new Error('MCP 协议版本不受支持');
}

function names(input: unknown, label: string): string[] | undefined {
  if (input === undefined) return undefined;
  if (!Array.isArray(input) || input.some(item => typeof item !== 'string' || !item.trim())) throw new Error(label + '必须是名称列表');
  return [...new Set(input)];
}

function argv(input: unknown): string[] | undefined {
  if (input === undefined) return undefined;
  if (!Array.isArray(input) || input.some(item => typeof item !== 'string' || item.includes('\0'))) throw new Error('MCP 参数必须是字符串列表');
  return [...input];
}

function optionalValue(value: unknown, previous: string | undefined, label: string): string | undefined {
  if (value === null || typeof value === 'string' && !value.trim()) return undefined;
  return optionalString(value === undefined ? previous : value, label);
}

const reservedHeaders = new Set(['host', 'cookie', 'content-type', 'content-length', 'accept', 'connection', 'transfer-encoding', 'last-event-id']);
function values(value: unknown, credentials: CredentialEnvironment, environment: boolean): Record<string, string> | undefined {
  if (value === undefined) return undefined;
  const entries = Object.entries(record(value, environment ? '环境变量' : 'HTTP 请求头'));
  for (const [key, value] of entries) {
    const valid = environment ? /^[a-zA-Z_][a-zA-Z_0-9]*$/u.test(key)
      : /^[!#$%&'*+.^_\x60|~0-9a-zA-Z-]+$/u.test(key) && !reservedHeaders.has(key.toLowerCase()) && !/^mcp-/iu.test(key);
    if (!valid || typeof value !== 'string') throw new Error('MCP 环境变量或请求头无效');
  }
  if (!environment && new Set(entries.map(([key]) => key.toLowerCase())).size !== entries.length) throw new Error('MCP 请求头重复');
  return Object.fromEntries(entries.map(([key, value]) => [key, credentials.put(value as string)]));
}

export function configuration(data: Obj, id: string, credentials: CredentialEnvironment, prior?: McpServer): Registration {
  checkRegistrationArgs(data);
  const transport = data.transport ?? prior?.transport ?? 'http';
  if (transport !== 'stdio' && transport !== 'http' && transport !== 'sse') throw new Error('MCP 连接类型无效');
  const sameTransport = transport === (prior?.transport ?? 'http');
  const url = transport === 'stdio' ? undefined : checkedUrl(data.url ?? prior?.url).href;
  const command = transport === 'stdio' ? string(data.command ?? prior?.command, 'MCP 启动命令') : undefined;
  if (command?.includes('\0')) throw new Error('MCP 启动命令无效');
  const args = transport === 'stdio' ? argv(data.args) ?? prior?.args ?? [] : undefined;
  const cwd = transport === 'stdio' ? optionalValue(data.cwd, prior?.cwd, 'MCP 工作目录') : undefined;
  const sameTarget = sameTransport && (transport === 'stdio'
    ? command === prior?.command && cwd === prior?.cwd && JSON.stringify(args) === JSON.stringify(prior?.args ?? [])
    : url === prior?.url);
  const reference = str(obj(data.token).credentialRef);
  if (reference) credentials.get(reference);
  const token = reference ? undefined : optionalValue(data.token, undefined, 'MCP 凭据');
  if (data.clearCredential === true && (reference || token || data.headers !== undefined)) throw new Error('请指定设置或清除凭据');
  const secret = transport === 'stdio' || data.clearCredential === true ? undefined
    : reference ?? (token ? credentials.put(token) : sameTarget ? prior?.secret : undefined);
  const timeout = data.timeout ?? prior?.timeout;
  if (timeout !== undefined && (typeof timeout !== 'number' || !Number.isInteger(timeout) || timeout < 100 || timeout > 600_000)) {
    throw new Error('MCP 超时须在 100 到 600000 毫秒之间');
  }
  const oauth = transport !== 'stdio' ? (typeof data.oauth === 'boolean' ? data.oauth : prior?.oauth) : undefined;
  const oauthClientId = optionalValue(data.oauthClientId, prior?.oauthClientId, 'OAuth 客户端 ID');
  const headers = transport !== 'stdio' && data.clearCredential !== true
    ? values(data.headers, credentials, false) ?? (sameTarget ? prior?.headers : undefined) : undefined;
  const environment = transport === 'stdio' ? values(data.env, credentials, true) ?? (sameTarget ? prior?.environment : undefined) : undefined;
  const keepOAuth = sameTarget && url !== undefined && oauth !== false && oauthClientId === prior?.oauthClientId
    && secret === prior?.secret && headers === prior?.headers && data.clearCredential !== true;
  return { id, revision: randomUUID(), transport, url, command, args, cwd, environment, headers, secret,
    title: optionalValue(data.title, prior?.title, 'MCP 服务名称'), version: versionOf(data.version ?? prior?.version),
    enabled: typeof data.enabled === 'boolean' ? data.enabled : prior?.enabled ?? true, timeout, oauth, oauthClientId,
    startApproved: transport === 'stdio' && (data.confirmStart === true || sameTarget && environment === prior?.environment && prior?.startApproved === true),
    oauthRef: keepOAuth ? prior?.oauthRef : undefined,
    includeTools: data.includeTools === null ? undefined : names(data.includeTools, '允许的工具') ?? prior?.includeTools,
    excludeTools: names(data.excludeTools, '停用的工具') ?? prior?.excludeTools,
    readOnlyTools: sameTarget && secret === prior?.secret && headers === prior?.headers && environment === prior?.environment && (keepOAuth || !prior?.oauthRef)
      ? names(data.readOnlyTools, '认可的只读工具') ?? prior?.readOnlyTools : names(data.readOnlyTools, '认可的只读工具'),
  };
}

export function importEntries(input: unknown): Obj[] {
  const source = typeof input === 'string' ? decodeJson(input, value=>record(value, 'MCP 配置')) : record(input,'MCP 配置');
  const map = source.mcpServers ?? source.servers ?? obj(source.mcp).servers ?? source.mcp;
  const rows = map ? Object.entries(record(map, 'MCP 服务')) : [[source.id ?? source.name, source] as const];
  if (!rows.length) throw new Error('配置内没有 MCP 服务');
  return rows.map(([id, value]) => {
    const item = record(value, 'MCP 服务');
    const transport = obj(item.transport);
    const kind = transport.type ?? item.type ?? item.transport;
    const command = item.command ?? transport.command;
    const url = item.httpUrl ?? item.url ?? transport.url;
    return { ...item, id: checkedId(id), url, confirmStart: false, readOnlyTools: undefined,
      token: typeof item.token === 'string' ? item.token : undefined,
      transport: command || kind === 'local' || kind === 'stdio' ? 'stdio' : kind === 'sse' ? 'sse' : 'http',
      command: isList(command) ? command[0] : command,
      args: isList(command) ? command.slice(1) : item.args ?? transport.args,
      headers: item.headers ?? transport.headers, env: item.env ?? item.environment,
      enabled: item.enabled ?? item.disabled !== true, includeTools: item.includeTools ?? item.allowTools,
      excludeTools: item.excludeTools ?? item.denyTools,
      version: item.version ?? (typeof item.protocol === 'string' ? item.protocol : undefined),
    };
  });
}

export function expand(value: string): string {
  return value.replace(/\{env:([A-Za-z_][A-Za-z_0-9]*)\}|\$\{(?:env:)?([A-Za-z_][A-Za-z_0-9]*)\}/gu, (_all, first: string, second: string) => {
    const name = first ?? second;
    const found = process.env[name];
    if (found === undefined) throw new Error('缺少 MCP 环境变量 ' + name);
    return found;
  });
}
