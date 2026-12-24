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
import { setOptionalField, isObject } from '@mokrew/contracts/field-values';
import { randomBytes } from 'node:crypto';
import { auth, isSpecType, type OAuthClientProvider, type OAuthDiscoveryState, type StoredOAuthClientInformation,
  type StoredOAuthTokens } from '@modelcontextprotocol/client';
import type { CredentialEnvironment, NetworkEnvironment } from '@mokrew/contracts/environment';
import { checkedUrl, type McpServer } from './configuration.js';
import type { AuthChallenge } from './connection.js';

interface Credentials {
  redirect: string;
  tokens?: StoredOAuthTokens;
  issuer?: string;
  client?: StoredOAuthClientInformation;
  discovery?: OAuthDiscoveryState;
}

function optionalString(value:unknown):value is string|undefined {
  return value===undefined || typeof value==='string';
}

function savedCredentials(value:unknown):value is Credentials {
  if(!isObject(value)||typeof value.redirect!=='string'||!optionalString(value.issuer))return false;
  const {tokens,client,discovery}=value;
  if(tokens!==undefined&&(!isObject(tokens)||!optionalString(tokens.issuer)||!isSpecType.OAuthTokens(tokens)))return false;
  if(client!==undefined&&(!isObject(client)||!optionalString(client.issuer)
      ||!isSpecType.OAuthClientInformation(client)&&!isSpecType.OAuthClientInformationFull(client)))return false;
  if(discovery===undefined)return true;
  if(!isObject(discovery)||typeof discovery.authorizationServerUrl!=='string'||!optionalString(discovery.resourceMetadataUrl))return false;
  const {authorizationServerMetadata,resourceMetadata}=discovery;
  return (authorizationServerMetadata===undefined || isSpecType.OAuthMetadata(authorizationServerMetadata)
      || isSpecType.OpenIdProviderDiscoveryMetadata(authorizationServerMetadata))
    && (resourceMetadata===undefined || isSpecType.OAuthProtectedResourceMetadata(resourceMetadata));
}

class Login implements OAuthClientProvider {
  readonly id = randomBytes(32).toString('base64url');
  readonly expires = Date.now() + 10 * 60_000;
  private verifier: string | undefined;
  url?: string;

  constructor(readonly registration: McpServer, readonly challenge: AuthChallenge, readonly data: Credentials) {}
  get redirectUrl() { return this.data.redirect }
  get clientMetadata() {
    return { client_name: 'Mokrew', redirect_uris: [this.redirectUrl], grant_types: ['authorization_code', 'refresh_token'],
      response_types: ['code'], token_endpoint_auth_method: 'none' };
  }
  state() { return this.id }
  clientInformation(context?: { issuer?: string }) {
    if (this.registration.oauthClientId) return { client_id: this.registration.oauthClientId };
    if (!context?.issuer || !this.data.issuer || context.issuer === this.data.issuer) return this.data.client;
    return undefined;
  }
  saveClientInformation(client: StoredOAuthClientInformation, context?: { issuer?: string }) {
    this.data.client = client;
    setOptionalField(this.data, 'issuer', context?.issuer);
  }
  tokens(context?: { issuer?: string }) {
    if (!context?.issuer || !this.data.issuer || context.issuer === this.data.issuer) return this.data.tokens;
    return undefined;
  }
  saveTokens(tokens: StoredOAuthTokens, context?: { issuer?: string }) {
    if (tokens.token_type.toLowerCase() !== 'bearer') throw new Error('MCP OAuth 服务要求当前未启用的令牌类型');
    this.data.tokens = tokens;
    setOptionalField(this.data, 'issuer', context?.issuer ?? this.data.issuer);
  }
  redirectToAuthorization(url: URL) { this.url = checkedUrl(url.href).href }
  saveCodeVerifier(code: string) { this.verifier = code }
  codeVerifier() {
    if (!this.verifier) throw new Error('MCP 登录请求已经失效');
    return this.verifier;
  }
  saveDiscoveryState(state: OAuthDiscoveryState) { this.data.discovery = state }
  discoveryState() { return this.data.discovery }
  invalidateCredentials(scope: 'all' | 'client' | 'tokens' | 'verifier' | 'discovery') {
    if (scope === 'all' || scope === 'client') delete this.data.client;
    if (scope === 'all' || scope === 'tokens') delete this.data.tokens;
    if (scope === 'all' || scope === 'verifier') this.verifier = undefined;
    if (scope === 'all' || scope === 'discovery') delete this.data.discovery;
  }
}

export class McpOAuth {
  private readonly pending = new Map<string, Login>();
  constructor(private readonly network: NetworkEnvironment, private readonly credentials: CredentialEnvironment) {}

  private read(config: McpServer): Credentials | undefined {
    if(!config.oauthRef)return;
    const data:unknown=JSON.parse(this.credentials.get(config.oauthRef));
    if(!savedCredentials(data))throw new Error('MCP OAuth 凭据无效，请重新授权。');
    return data;
  }
  token(config: McpServer): string | undefined { return this.read(config)?.tokens?.access_token }

  private options(login: Login, signal: AbortSignal) {
    return { serverUrl: checkedUrl(login.registration.url), ...login.challenge,
      fetchFn: (input: string | URL | Request, init?: RequestInit) => {
        checkedUrl(input instanceof Request ? input.url : String(input));
        return this.network.request(input, { ...init, redirect: 'error', signal });
      },
    };
  }

  async start(config: McpServer, redirect: string, challenge: AuthChallenge, signal: AbortSignal) {
    for (const [id, login] of this.pending) {
      if (login.expires <= Date.now() || login.registration.revision === config.revision) this.pending.delete(id);
    }
    if (this.pending.size >= 12) throw new Error('已有过多待完成的 MCP 登录');
    const prior = this.read(config);
    const data = prior?.redirect === redirect ? { ...prior } : { redirect };
    if ('tokens' in data) delete data.tokens;
    const login = new Login(config, challenge, data);
    await auth(login, { ...this.options(login, signal), forceReauthorization: true });
    if (!login.url) throw new Error('MCP 服务未返回授权地址');
    this.pending.set(login.id, login);
    return { url: login.url };
  }

  async finish(state: string, code: string | undefined, iss: string | undefined, signal: AbortSignal,
    stillCurrent: (config: McpServer) => boolean) {
    const login = this.pending.get(state);
    this.pending.delete(state);
    if (!login || login.expires <= Date.now() || !stillCurrent(login.registration)) throw new Error('MCP 登录请求已经失效');
    if (!code) throw new Error('MCP 登录已取消');
    const result = await auth(login, { ...this.options(login, signal), authorizationCode: code, ...(iss !== undefined && { iss }) });
    if (result !== 'AUTHORIZED' || !login.data.tokens || !stillCurrent(login.registration)) throw new Error('MCP 登录无法保存');
    return { registration: login.registration, credential: this.credentials.put(JSON.stringify(login.data)) };
  }

  async refresh(config: McpServer, challenge: AuthChallenge, signal: AbortSignal): Promise<string | undefined> {
    const saved = this.read(config);
    if (!saved?.tokens?.refresh_token) return;
    const login = new Login(config, challenge, saved);
    const result = await auth(login, this.options(login, signal));
    if (result === 'AUTHORIZED' && login.data.tokens) return this.credentials.put(JSON.stringify(login.data));
    return undefined;
  }

  close(): void { this.pending.clear() }
}
