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
import { readRuntimeConnection } from '@mokrew/contracts/action-results';
import { createInterface } from 'node:readline/promises';
import { Writable } from 'node:stream';
import { setTimeout as delay } from 'node:timers/promises';
import type { SshPrompt } from '@mokrew/contracts/server';
import type { Client } from '@mokrew/tree/transport';
import { safeTerminal } from './conversation.js';
import type { Result } from './conversation.js';

async function answer(prompt: SshPrompt, signal: AbortSignal): Promise<string> {
  if (!process.stdin.isTTY) throw new Error('SSH 需要交互验证，请在终端或管理中心连接');
  const secret = prompt.kind === 'secret';
  const output = secret ? new Writable({ write(_chunk: Uint8Array | string, _encoding, done) { done() } }) : process.stderr;
  const terminal = createInterface({ input: process.stdin, output, terminal: true, historySize: 0 });
  const canceled = new AbortController();
  terminal.once('SIGINT', () => canceled.abort());
  terminal.once('close', () => canceled.abort());
  try {
    process.stderr.write(safeTerminal(prompt.text) + '\n');
    const question = prompt.kind === 'confirm' ? '信任并继续？ [y/N] ' : prompt.kind === 'notice' ? '按 Enter 继续 ' : '';
    const result = await terminal.question(question, { signal: AbortSignal.any([canceled.signal, signal]) });
    return prompt.kind === 'confirm' ? (/^y(?:es)?$/iu.test(result.trim()) ? 'yes' : 'no') : result;
  } finally { terminal.close(); if (secret) process.stderr.write('\n') }
}

export async function connectSsh(client: Client, host: string | undefined, json: boolean, signal: AbortSignal): Promise<Result> {
  if (!host) {
    const state = await client.call('runtime.ssh.status', {}, signal).then(readRuntimeConnection);
    const hosts = state.hosts.map(safeTerminal).join('、');
    return { data: { hosts: state.hosts }, text: '用法  mokrew connect <SSH 主机>  或  mk conn <SSH 主机>'
      + '\n已保存  ' + (hosts || '暂无 SSH 主机') };
  }
  if (!json) process.stderr.write('正在连接 ' + safeTerminal(host) + '…\n');
  let state = await client.call('runtime.ssh.connect', { host }, signal).then(readRuntimeConnection);
  if (!state.attempt) throw new Error('SSH 连接请求已结束');
  const id = state.attempt.id;
  let used = false;
  try {
    for (;;) {
      const attempt = state.attempt;
      if (!attempt || attempt.id !== id) throw new Error('SSH 连接请求已结束');
      if (attempt.state === 'failed') throw new Error(attempt.error ?? 'SSH 连接失败');
      if (attempt.state === 'ready') {
        const selected = await client.call('runtime.ssh.use', { id }, signal).then(readRuntimeConnection);
        if (!selected.target) throw new Error('SSH 连接尚未就绪');
        used = true;
        return { data: { host: selected.target.host, connection: 'remote', online: true },
          text: '运行端  远程 · ' + safeTerminal(selected.target.host) + ' · 已连接' };
      }
      if (attempt.prompt) {
        const response = await answer(attempt.prompt, signal);
        await client.call('runtime.ssh.answer', { id, prompt: attempt.prompt.id, response }, signal);
      }
      await delay(120, undefined, { signal });
      state = await client.call('runtime.ssh.status', {}, signal).then(readRuntimeConnection);
    }
  } finally {
    if (!used) await client.call('runtime.ssh.cancel', { id }, AbortSignal.timeout(1000)).catch(() => {});
  }
}
