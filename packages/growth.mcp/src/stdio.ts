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
import { decodeJson } from '@mokrew/contracts/json-values';
import type { ProcessEnvironment } from '@mokrew/contracts/environment';
import { parseJSONRPCMessage, type JSONRPCMessage, type Transport } from '@modelcontextprotocol/client';

type OpenPipe = ProcessEnvironment['openPipe'];

export class StdioTransport implements Transport {
  private pipe: ReturnType<OpenPipe> | undefined;
  private buffer = '';
  onclose?: () => void;
  onerror?: (error: Error) => void;
  onmessage?: Transport['onmessage'];

  constructor(private readonly openPipe: OpenPipe, private readonly args: Parameters<OpenPipe>,
    private readonly onStderr: (chunk: string) => void) {}

  // The SDK uses these two accessors to recognize the stdio negotiation rules.
  get pid() { return this.pipe?.child.pid }
  get stderr() { return this.pipe?.child.stderr }

  start(): Promise<void> {
    if (this.pipe) throw new Error('MCP 子进程已经启动');
    const pipe = this.pipe = this.openPipe(...this.args);
    const { child } = pipe;
    child.stdout.setEncoding('utf8');
    child.stderr.setEncoding('utf8');
    child.stdout.on('data', (chunk: string) => this.receive(chunk));
    child.stderr.on('data', this.onStderr);
    child.stdin.on('error', error => this.onerror?.(error instanceof Error ? error : new Error(String(error))));
    child.on('error', error => this.onerror?.(error instanceof Error ? error : new Error(String(error))));
    child.once('close', () => { if (this.pipe === pipe) this.pipe = undefined; this.onclose?.() });
    return new Promise((resolve, reject) => {
      const failed = (error: Error) => { child.off('spawn', started); reject(error) };
      const started = () => { child.off('error', failed); resolve() };
      child.once('error', failed);
      child.once('spawn', started);
    });
  }

  private receive(chunk: string) {
    this.buffer += chunk;
    const lines = this.buffer.split('\n');
    this.buffer = lines.pop() ?? '';
    const sizeLimit = 64 * 1024 * 1024;
    try {
      if (Buffer.byteLength(this.buffer) > sizeLimit) throw new Error('MCP 消息超过读取限制');
      for (const line of lines) {
        if (!line.trim()) continue;
        if (Buffer.byteLength(line) > sizeLimit) throw new Error('MCP 消息超过读取限制');
        const message = decodeJson(line, parseJSONRPCMessage);
        this.onmessage?.(message);
      }
    } catch {
      this.onerror?.(new Error('MCP 子进程输出无效的 JSON-RPC 消息，或消息超出读取限制'));
      void this.close().catch((error: unknown) => this.onerror?.(error instanceof Error ? error : new Error(String(error))));
    }
  }

  async send(message: JSONRPCMessage): Promise<void> {
    const input = this.pipe?.child.stdin;
    if (!input?.writable) throw new Error('MCP 子进程已停止');
    await new Promise<void>((resolve, reject) => input.write(JSON.stringify(message) + '\n', error => error ? reject(error) : resolve()));
  }

  async close(): Promise<void> {
    const pipe = this.pipe;
    if (pipe) await pipe.close();
  }
}
