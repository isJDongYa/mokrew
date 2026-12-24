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
import { isList } from '@mokrew/contracts/field-values';
import { setImmediate } from 'node:timers/promises';
import type { createPptxPageCache } from './pageCache.js';
import type { Source } from './pageRaster.js';
import { slideRenderOptions, type SlideRules } from '../compatibility/profiles.js';

type Cache = ReturnType<typeof createPptxPageCache>;
type Output = ReturnType<Cache['render']> & { revision: number; snapshot: string };
type Request = { target?: unknown; snapshot: string; slideIds: string[]; width: number; signal?: AbortSignal };

// Exporters own a read-only version. Foreground edits, page selection and
// inspection do not enter this queue. One page per turn, with backpressure
// from the output sink, keeps long exports from monopolizing the session.
export function createPptxExportQueue(cache: Cache, rules?: SlideRules) {
  const lifetime = new AbortController();
  let running = 0;
  async function stream(source: Source, revision: number, request: Request,
    write: (page: Output, signal: AbortSignal) => Promise<void> | void) {
    const signal = request.signal ? AbortSignal.any([lifetime.signal, request.signal]) : lifetime.signal;
    signal.throwIfAborted();
    if (source.snapshot !== request.snapshot) throw new Error('导出快照已过期，请重新读取。');
    if (running >= 3) throw new Error('导出任务已满，请在当前任务结束后重试。');
    if (!isList(request.slideIds) || !request.slideIds.length || request.slideIds.length > 10000 ||
        request.slideIds.some(id => typeof id !== 'string' || !id) || typeof write !== 'function')
      throw new TypeError('需要提供有效的导出页面和接收端。');
    const ids = [...request.slideIds], width = request.width;
    const renderOptions = slideRenderOptions(request.target, rules);
    const available = new Set(source.ast.presentation.slides.map((page: { id: string }) => page.id));
    if (ids.some(id => !available.has(id))) throw new Error('找不到要导出的幻灯片。');
    running++;
    try {
      for (const slideId of ids) {
        await setImmediate(undefined, { signal });
        signal.throwIfAborted();
        const page = await cache.renderAsync(source, source, { slideId, width, output: 'print', ...renderOptions }, signal);
        signal.throwIfAborted();
        const pending = write({ ...page, revision, snapshot: source.snapshot }, signal);
        if (pending) {
          let onAbort: (() => void) | undefined;
          const stop = new Promise<never>((_, reject) => {
            onAbort = () => {
              try { signal.throwIfAborted(); } catch (reason) { reject(reason); }
            };
            if (signal.aborted) onAbort();
            else signal.addEventListener('abort', onAbort, { once: true });
          });
          try { await Promise.race([pending, stop]) }
          finally { if (onAbort) signal.removeEventListener('abort', onAbort) }
        }
        signal.throwIfAborted();
      }
      return { snapshot: source.snapshot, revision, count: ids.length };
    } finally { running-- }
  }
  return { stream, size: () => running, close: () => lifetime.abort() };
}
