import { decodeJson, obj } from './json-values.js';
import type { Obj } from './json-values.js';

export async function* jsonFrames(response: Response, onDone?: () => void): AsyncGenerator<Obj> {
  if (!response.headers.get('content-type')?.includes('text/event-stream')) {
    const value: unknown = await response.json();
    yield* (Array.isArray(value) ? value.map(obj) : [obj(value)]);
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
