import type { RequestListener, Server } from 'node:http';
import type { ListenOptions } from 'node:net';
import { trait } from '@mokrew/trait';

export interface ServerOptions {
  host?: string;
  port?: number;
  cert?: string;
  key?: string;
  desktopHostToken?: string;
}

export interface ServerAddress { pid: number; socket: string; url?: string }
export interface ServerConnection { address: ServerAddress; token: string }

export interface ServerPlatform {
  material(name: string): string | undefined;
  listen(handler: RequestListener, options: ListenOptions, tls?: { cert: Buffer; key: Buffer }): Promise<Server>;
}

export interface ServerEntry {
  listen(options: ServerOptions | undefined, platform: ServerPlatform): Promise<ServerConnection>;
}

export const server = trait<ServerEntry>('mokrew.server', 'call', 'listen');
