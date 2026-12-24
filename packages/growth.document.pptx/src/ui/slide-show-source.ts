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
import { optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readPlayback = reader(shape<{content: Playback}>({content: shape({snapshot: text, token: optional(text), mime: optional(text), base64: optional(text)})}), 'document.preview');

type Asset = { mime: string; base64: string };
type Playback = { snapshot: string; token?: string; mime?: string; base64?: string };
export type SlideShowSource = ReturnType<typeof slideShowSource>;

// The author may keep editing while a show is running. Lazy loads for later
// slides must use the same revision as the page roster captured at startup.
export function slideShowSource(app: Workbench, scope: Record<string, unknown>, snapshot: string) {
  const lifetime = new AbortController();
  const { signal } = lifetime;
  const request = async (action: 'start' | 'stop' | 'asset', token?: string, resource?: string) => {
    const { content } = readPlayback(await app.api('document.preview', {
      ...scope, view: 'presentation-playback', action, snapshot, token, resource,
    }, action === 'asset' ? signal : undefined));
    if (content.snapshot !== snapshot) throw new Error('Slide show revision changed');
    return content;
  };
  const ready = request('start').then(({ token }) => {
    if (!token) throw new Error('Slide show source unavailable');
    return token;
  });
  const read = async (resource: string): Promise<Asset> => {
    const token = await ready;
    signal.throwIfAborted();
    const { mime, base64 } = await request('asset', token, resource);
    signal.throwIfAborted();
    if (!mime || !base64) throw new Error('Missing slide show asset');
    return { mime, base64 };
  };
  const media = new Map<string, { url?: string; ready: Promise<string> }>();
  function close() {
    if (signal.aborted) return;
    lifetime.abort();
    for (const item of media.values()) if (item.url) URL.revokeObjectURL(item.url);
    media.clear();
    // Closing the document also drops all its outstanding shows.
    void ready.then(token => request('stop', token)).catch(() => {});
  }
  return { ready, signal, read, media, close };
}
