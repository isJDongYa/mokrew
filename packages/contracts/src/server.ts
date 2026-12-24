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
import type { RequestListener, Server } from 'node:http';
import type { ListenOptions } from 'node:net';
import type { Readable } from 'node:stream';
import { trait } from '@mokrew/trait';
import type { EntryName } from './entries.js';

export interface BrowserModule {
  script(file: string): Uint8Array | undefined;
}
export const browserModule = trait<BrowserModule>('mokrew.web.module', 'call', 'script');

export interface ImageCollection {
  image(name: string): Uint8Array | undefined;
}
export const imageCollection = trait<ImageCollection>('mokrew.web.images', 'call', 'image');

export interface ServerOptions {
  host?: string;
  port?: number;
  cert?: string;
  key?: string;
  desktopHostToken?: string;
}

export interface ServerAddress { pid: number; socket: string; url?: string }
export interface ServerConnection { address: ServerAddress; token: string }

export type RuntimeMode = 'desktop' | 'tui' | 'persistent';
export interface ManagedRuntimeInfo {
  mode: RuntimeMode;
  url: string;
  directory: string;
  pid: number;
  connections: number;
  activeTurns: number;
}

export interface SshPrompt {
  id: string;
  kind: 'confirm' | 'secret' | 'notice';
  text: string;
}

export interface RuntimeConnection {
  available: boolean;
  hosts: string[];
  target?: { host: string; route: string; online: boolean; error?: string };
  attempt?: { id: string; host: string; state: 'connecting' | 'ready' | 'failed'; prompt?: SshPrompt; error?: string };
}

export interface RuntimeRelay {
  request(entry: EntryName, method: 'GET' | 'POST', path: string, body: string | undefined, signal: AbortSignal, range?: string):
    Promise<{ status: number; headers: Record<string, string>; body: Readable }>;
}

export interface RuntimeConnections {
  control(scope: string, action: string, args: Record<string, unknown>): RuntimeConnection;
  route(scope: string, route: string): RuntimeRelay;
}

export interface ServerPlatform {
  licenseText?(key: string): string | undefined;
  licenseAction?(request: Record<string, unknown>): unknown;
  material(name: string): string | undefined;
  presentation?(path: string, body: Buffer): Buffer;
  listen(handler: RequestListener, options: ListenOptions, tls?: { cert: Buffer; key: Buffer }): Promise<Server>;
  runtimeInfo?(): ManagedRuntimeInfo | undefined;
  desktopHostToken?(): string | undefined;
  trackConnection?(): () => void;
  connections?: RuntimeConnections;
}

export interface ServerEntry {
  listen(options: ServerOptions | undefined, platform: ServerPlatform): Promise<ServerConnection>;
}

export const server = trait<ServerEntry>('mokrew.server', 'call', 'listen');
