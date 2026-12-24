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
import { finite, flag, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { once } from 'node:events';
import { StringDecoder } from 'node:string_decoder';
import { connectLocal, dataDirectory } from '@mokrew/tree/transport';

interface Frame { data: string; offset: number; active: boolean; title?: string; }

const frameFields = { data: text, offset: finite, active: flag, title: optional(text) };
const readFrame = reader(shape<Frame>(frameFields), 'terminal frame');
const readAttachment = reader(shape<Frame & { handle: string }>({ handle: text, ...frameFields }), 'terminal attachment');

export async function attachTerminal(ticket: string): Promise<void> {
  const input = process.stdin;
  const output = process.stdout;
  if (!ticket || !input.isTTY || !output.isTTY) throw new Error('请在交互式终端使用接入凭证');
  const connected = await connectLocal(dataDirectory(), 'cli');
  if (!connected) throw new Error('本机运行端未启动');
  const client = connected;
  const signal = new AbortController();
  const close = () => signal.abort();
  const wasRaw = input.isRaw;
  // A fresh TTY has readableFlowing === null. isPaused() misses this case
  // and leaves stdin referenced after the last data listener is removed.
  const wasFlowing = input.readableFlowing;
  let offset = 0;
  let title: string | undefined;
  let handle: string | undefined;
  let failure: unknown;
  let serial = Promise.resolve();
  let reading = false;
  let dirty = false;
  let raw = false;
  const decoder = new StringDecoder('utf8');
  function send(action: string, args: Record<string, unknown>): void {
    if (!handle || signal.signal.aborted) return;
    serial = serial.then(() => client.call('terminal.external.' + action, { handle, ...args }, signal.signal)).then(() => {}, failed);
  }
  function failed(error: unknown): void {
    if (!signal.signal.aborted) { failure = error; close() }
  }
  const resized = () => send('resize', { cols: output.columns || 80, rows: output.rows || 24 });
  const typed = (value: Buffer) => {
    if (value.length === 1 && value[0] === 29) close();
    else {
      const data = decoder.write(value);
      if (data) send('write', { input: data });
    }
  };
  const display = async (frame: Frame) => {
    if (frame.offset > offset && offset > 0) output.write('\x1bc');
    const text = frame.data.slice(Math.max(0, offset - frame.offset));
    offset = frame.offset + frame.data.length;
    if (text && !output.write(text)) await once(output, 'drain', { signal: signal.signal }).then(() => undefined);
    const next = (frame.title ?? 'Mokrew').replace(/[\x00-\x1f\x7f-\x9f]/gu, '');
    if (next !== title || /\x1b\](?:0|2);/u.test(text)) {
      title = next;
      output.write('\x1b]0;' + title + '\x07');
    }
    if (!frame.active) close();
  };
  const update = () => {
    dirty = true;
    if (reading || signal.signal.aborted) return;
    reading = true;
    void (async () => {
      while (dirty && !signal.signal.aborted) {
        dirty = false;
        await display(await client.call('terminal.external.read', { handle }, signal.signal).then(readFrame));
      }
    })().catch(failed).finally(() => { reading = false; if (dirty && !signal.signal.aborted) update() });
  };
  try {
    const starting = await client.call('terminal.external.attach', { ticket }).then(readAttachment);
    handle = starting.handle;
    input.setRawMode(true);
    raw = true;
    input.on('data', typed);
    input.on('end', close);
    input.on('error', failed);
    output.on('resize', resized);
    process.on('SIGTERM', close);
    process.on('SIGHUP', close);
    input.resume();
    await display(starting);
    resized();
    update();
    if (!signal.signal.aborted) await client.subscribe(update, signal.signal).catch(failed);
  } finally {
    close();
    input.off('data', typed);
    input.off('end', close);
    input.off('error', failed);
    output.off('resize', resized);
    process.off('SIGTERM', close);
    process.off('SIGHUP', close);
    if (raw) {
      if (!wasFlowing) input.pause();
      input.setRawMode(wasRaw);
    }
    if (handle) {
      const detached = await client.call('terminal.external.detach', { handle }, AbortSignal.timeout(1200)).then(reader(flag)).catch(() => undefined);
      // Revocation and an agent closing the terminal both invalidate the handle
      // before the next read. Only a confirmed release is a normal remote exit.
      if (detached === false) failure = undefined;
    }
    await client.close();
    output.write('\x1b[?1049l\x1b[?25h\x1b[0m');
  }
  if (failure) throw failure;
}
