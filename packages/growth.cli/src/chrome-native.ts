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
import { byteChunks } from '@mokrew/contracts/streams';
import { reader, text } from '@mokrew/contracts/response-checks';
import { setTimeout as delay } from 'node:timers/promises';
import { connect, type Client } from '@mokrew/tree/transport';

export async function chromeNative(args: string[]): Promise<number> {
  const [directory, extension, origin] = args;
  if (!directory || !extension || origin !== 'chrome-extension://' + extension + '/' || !/^[a-p]{32}$/u.test(extension)) {
    throw new Error('Chrome 扩展连接来源无效');
  }
  delete process.env.MOKREW_RUNTIME_URL;
  const controller = new AbortController();
  const signal = controller.signal;
  const stop = () => controller.abort();
  process.stdin.once('end', stop);
  process.stdin.once('error', stop);
  process.stdout.once('error', stop);
  process.stdin.resume();
  let client: Client | undefined;
  let id: string | undefined;
  let receiving: Promise<void> | undefined;
  try {
    for (let index = 0; index < 8 && !client && !signal.aborted; index += 1) {
      client = await connect(directory);
      if (!client) await delay(500, undefined, { signal });
    }
    if (!client) throw new Error('本机 Mokrew 运行端尚未启动');
    id = await client.call('browser.extension.join', { extension }, signal).then(reader(text));
    const owner = id;
    const active = client;
    receiving = (async () => {
      let buffer = Buffer.alloc(0);
      for await (const chunk of byteChunks(process.stdin)) {
        buffer = Buffer.concat([buffer, chunk]);
        while (buffer.length >= 4) {
          const length = buffer.readUInt32LE();
          if (length > 4 * 1024 * 1024) throw new Error('Chrome 扩展消息超出限制');
          if (buffer.length < length + 4) break;
          const message: unknown = JSON.parse(buffer.subarray(4, length + 4).toString('utf8'));
          buffer = buffer.subarray(length + 4);
          await active.call('browser.extension.reply', { id: owner, message }, signal);
        }
      }
    })().catch((error: unknown) => {
      if (!signal.aborted) process.stderr.write(String(error) + '\n');
    }).finally(stop);
    while (!signal.aborted) {
      const message = await client.call('browser.extension.next', { id }, signal);
      if (message === null) continue;
      const body = Buffer.from(JSON.stringify(message));
      if (body.length > 1024 * 1024) throw new Error('发往 Chrome 扩展的消息超出限制');
      const header = Buffer.alloc(4);
      header.writeUInt32LE(body.length);
      await new Promise<void>((resolve, reject) => process.stdout.write(Buffer.concat([header, body]),
        error => error ? reject(error) : resolve()));
    }
  } catch (error) {
    if (!signal.aborted) throw error;
  } finally {
    stop();
    process.stdin.destroy();
    await receiving;
    if (client && id) await client.call('browser.extension.leave', { id }, AbortSignal.timeout(1500)).catch(() => undefined);
    await client?.close();
  }
  return 0;
}
