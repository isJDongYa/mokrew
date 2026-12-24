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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { pathToFileURL } from 'node:url';
import { basename, resolve } from 'node:path';
import { homedir } from 'node:os';
import { Client, SSEClientTransport, StreamableHTTPClientTransport, extractWWWAuthenticateParams,
  type ElicitResult, type Transport } from '@modelcontextprotocol/client';
import type { CredentialEnvironment, NetworkEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { currentVersion, checkedUrl, expand, legacyVersions, type McpServer } from './configuration.js';
import { StdioTransport } from './stdio.js';

export interface AuthChallenge { resourceMetadataUrl?: URL; scope?: string }
interface Hooks {
  network: NetworkEnvironment;
  credentials: CredentialEnvironment;
  processes: Pick<ProcessEnvironment, 'openPipe'>;
  version: string;
  signal: AbortSignal;
  token(): string | undefined;
  challenged(challenge: AuthChallenge): void;
  changed(): void;
  closed(): void;
  stderr(text: string): void;
  input(params: unknown, signal: AbortSignal): Promise<ElicitResult>;
}

export interface Connection {
  client: Client;
  close(): Promise<void>;
}

const inherited = ['PATH', 'HOME', 'USERPROFILE', 'TMPDIR', 'TEMP', 'TMP', 'SystemRoot', 'SYSTEMROOT',
  'ComSpec', 'COMSPEC', 'PATHEXT', 'APPDATA', 'LOCALAPPDATA', 'LANG', 'LC_ALL'];

function environment(config: McpServer, credentials: CredentialEnvironment): NodeJS.ProcessEnv {
  const result: NodeJS.ProcessEnv = {};
  for (const key of inherited) if (process.env[key] !== undefined) result[key] = process.env[key];
  for (const [key, reference] of Object.entries(config.environment ?? {})) result[key] = expand(credentials.get(reference));
  return result;
}

export function secretHeaders(config: McpServer, credentials: CredentialEnvironment): Headers {
  const headers = new Headers();
  for (const [name, reference] of Object.entries(config.headers ?? {})) headers.set(name, expand(credentials.get(reference)));
  if (config.secret) headers.set('authorization', 'Bearer ' + expand(credentials.get(config.secret)));
  return headers;
}

export async function connect(config: McpServer, hooks: Hooks): Promise<Connection> {
  let lastStatus: number | undefined;
  const requested = config.version;
  const local = config.transport === 'stdio';
  const workingDirectory = resolve(homedir(), config.cwd ?? '.');
  const root = local && config.cwd ? workingDirectory : undefined;
  const timeout = Math.min(config.timeout ?? 6500, 20_000);
  const changed = { autoRefresh: false, onChanged: () => hooks.changed() };
  const endpoint = config.url ? checkedUrl(config.url) : undefined;
  const headers = secretHeaders(config, hooks.credentials);
  const fetch = (input: string | URL | Request, init?: RequestInit) => {
    const url = checkedUrl(input instanceof Request ? input.url : String(input));
    if (!endpoint || url.origin !== endpoint.origin) throw new Error('MCP 请求离开已配置的服务来源');
    const requestHeaders = new Headers(input instanceof Request && !init?.headers ? input.headers : init?.headers);
    if (!requestHeaders.has('authorization')) {
      const token = hooks.token();
      if (token) requestHeaders.set('authorization', 'Bearer ' + token);
    }
    const cleanup = (init?.method ?? (input instanceof Request ? input.method : '')).toUpperCase() === 'DELETE';
    const signal = init?.signal ?? (input instanceof Request ? input.signal : undefined);
    return hooks.network.request(input, { ...init, headers: requestHeaders, redirect: 'error',
      signal: AbortSignal.any([cleanup ? AbortSignal.timeout(1200) : hooks.signal, ...(signal ? [signal] : [])]) }).then(response => {
      lastStatus = response.status;
      if (response.status === 401 || response.status === 403) {
        const { resourceMetadataUrl, scope, error } = extractWWWAuthenticateParams(response);
        if (response.status === 401 || error === 'insufficient_scope') hooks.challenged(omitUndefined({ resourceMetadataUrl, scope }));
      }
      return response;
    });
  };

  async function open(transport: Transport, legacySse = false): Promise<Connection> {
    const supportedProtocolVersions = requested === 'auto' || legacySse ? [currentVersion, ...legacyVersions]
      : [requested];
    const mode = legacySse ? 'legacy' : requested === currentVersion ? { pin: currentVersion } : requested === 'auto' ? 'auto' : 'legacy';
    const client = new Client({ name: 'mokrew', version: hooks.version }, {
      capabilities: { ...(root ? { roots: {} } : {}), elicitation: { form: {}, url: {} } },
      supportedProtocolVersions,
      versionNegotiation: { mode, probe: { timeoutMs: Math.min(timeout, 3000) } },
      listChanged: { tools: changed, resources: changed, prompts: changed },
    });
    if (root) {
      client.setRequestHandler('roots/list', async () => ({ roots: [{ uri: pathToFileURL(root).href, name: basename(root) }] }));
    }
    client.setRequestHandler('elicitation/create', (request, context) => hooks.input(request.params, context.mcpReq.signal));
    try {
      await client.connect(transport, { signal: hooks.signal, timeout });
      hooks.signal.throwIfAborted();
    } catch (error) {
      await client.close().catch(() => {});
      await transport.close().catch(() => {});
      throw error;
    }
    client.onclose = hooks.closed;
    return { client, async close() {
      delete client.onclose;
      if (transport instanceof StreamableHTTPClientTransport && transport.sessionId) {
        await transport.terminateSession().catch(() => {});
      }
      await client.close();
    } };
  }

  if (local) {
    if (!config.command) throw new Error('MCP stdio 未配置启动命令');
    return open(new StdioTransport(hooks.processes.openPipe,
      [expand(config.command), (config.args ?? []).map(expand), workingDirectory, environment(config, hooks.credentials)], hooks.stderr));
  }
  if (!endpoint) throw new Error('MCP 服务未配置地址');
  const options = { fetch, requestInit: { headers } };
  if (config.transport === 'sse') return open(new SSEClientTransport(endpoint, options), true);
  try { return await open(new StreamableHTTPClientTransport(endpoint, options)) }
  catch (error) {
    if (requested !== 'auto' || hooks.signal.aborted || ![404, 405, 415].includes(lastStatus ?? 0)) throw error;
    return open(new SSEClientTransport(endpoint, options), true);
  }
}
