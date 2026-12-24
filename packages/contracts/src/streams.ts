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
import { isList } from './field-values.js';
import { decodeJson, obj } from './json-values.js';
import type { Obj } from './json-values.js';

export async function* jsonFrames(response: Response, onDone?: () => void): AsyncGenerator<Obj, void, void> {
  if (!response.headers.get('content-type')?.includes('text/event-stream')) {
    const value: unknown = await response.json();
    yield* (isList(value) ? value.map(obj) : [obj(value)]);
    return;
  }
  if (!response.body) throw new Error('流式响应没有正文');
  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let buffer = '';
  try {
    for (;;) {
      const { done, value } = await reader.read();
      buffer += decoder.decode(value, { stream: !done });
      const parts = buffer.split(/\r?\n\r?\n/);
      buffer = parts.pop() ?? '';
      if (done && buffer.trim()) parts.push(buffer);
      for (const part of parts) {
        const data = part.split(/\r?\n/).filter(line => line.startsWith('data:'))
          .map(line => line.slice(5).replace(/^ /, '')).join('\n');
        if (!data) continue;
        if (data === '[DONE]') { onDone?.(); return }
        yield decodeJson(data, obj);
      }
      if (done) break;
    }
  } finally {
    await reader.cancel().catch(() => undefined);
    reader.releaseLock();
  }
}

// Node stream iterators can also yield object-mode values. Only consume bytes
// and explicitly encoded text at file, terminal, and transport boundaries.
export async function* byteChunks(input: AsyncIterable<unknown, void, void>): AsyncGenerator<Buffer, void, void> {
  for await (const chunk of input) {
    if (Buffer.isBuffer(chunk)) yield chunk;
    else if (typeof chunk === 'string' || chunk instanceof Uint8Array) yield Buffer.from(chunk);
    else throw new TypeError('数据流没有返回字节');
  }
}
