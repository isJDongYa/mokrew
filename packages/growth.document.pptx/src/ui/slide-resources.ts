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
import { abortReason } from './slide-inputs.js';
import { element } from '@mokrew/workbench/ui/elements';
import { renderSlidePictureEffects } from './slide-picture-effects.js';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import { decodeBase64, type Caption } from '@mokrew/workbench/ui/values';
import { type Fields } from '@mokrew/contracts/field-values';
import type { SlideShowSource } from './slide-show-source.js';

type SlideAsset = { mime: string; base64: string };
export type SlideResources = {
  pictureUrl(resource: string): Promise<string>;
  version(): { revision: number; astRevision?: number } | undefined;
  read(id: string, revision: number | undefined, signal: AbortSignal): Promise<SlideAsset>;
};
export type SlideAssetScope = ReturnType<typeof createSlideAssets>;

function createSlideAssets(signal: AbortSignal, read: (resource: string) => Promise<string>, verify: () => void,
  cache: Map<string, string>, allowOleDecodeFailure = false, playback?: { source: SlideShowSource; visible?: Promise<void> }) {
  const requests: Promise<unknown>[] = [];
  const load = async (source: string): Promise<string> => {
    verify();
    const resource = source.replace(/^echo-resource:/u, '');
    const cached = cache.get(resource);
    if (cached) return cached;
    const url = await read(resource);
    verify();
    cache.set(resource, url);
    if (cache.size > 48) {
      const oldest = cache.keys().next();
      if (!oldest.done) cache.delete(oldest.value);
    }
    return url;
  };
  const track = (request: Promise<unknown>) => { requests.push(request) };
  function picture(resource: string, effects?: Fields[], fallback?: string, place?: (url: string) => string) {
    const image = element('img', 'preview-image');
    const stop = () => image.removeAttribute('src');
    signal.addEventListener('abort', stop, { once: true });
    const attempts = [{ resource, effects }, ...(effects?.length ? [{ resource }] : []), ...(fallback ? [{ resource: fallback }] : [])];
    track((async () => {
      let failure: unknown;
      for (const candidate of attempts) {
        try {
          const key = candidate.resource.replace(/^echo-resource:/u, '');
          const original = await load(candidate.resource);
          const source = 'effects' in candidate && candidate.effects?.length
            ? await renderSlidePictureEffects(original, candidate.effects) : original;
          verify();
          image.src = place?.(source) || source;
          try {
            await image.decode();
          } catch (error) {
            verify();
            if (cache.get(key) === original) cache.delete(key);
            throw error;
          }
          verify();
          return;
        } catch (error) {
          verify();
          failure = error;
        }
      }
      throw failure;
    })().finally(() => signal.removeEventListener('abort', stop)));
    return image;
  }
  return {
    signal, load, track, picture, allowOleDecodeFailure, playback,
    url(source: string) { const request = load(source); track(request); return request },
    async ready() {
      const results = playback ? await Promise.allSettled(requests) : undefined;
      if (!playback) await Promise.all(requests);
      verify();
      return results?.filter(item => item.status === 'rejected').length ?? 0;
    },
  };
}

export function previewSlideAssets(signal: AbortSignal, read: (resource: string) => Promise<Blob>) {
  return createSlideAssets(signal, async key => {
    const blob = await read(key);
    signal.throwIfAborted();
    const url = URL.createObjectURL(blob);
    signal.addEventListener('abort', () => URL.revokeObjectURL(url), { once: true });
    return url;
  }, () => signal.throwIfAborted(), new Map<string, string>());
}

export function createSlideResources(host: SlideResources, local: (text: Caption) => string) {
  const pictureVariants = new Map<string, Promise<string>>();
  const selectedVideoFiles = new Map<string,string>();
  const slideMediaSources = new Map<string, { url?: string; blob?: Blob; ready: Promise<string> }>();
  let slideMediaRequests = new AbortController();
  const slidePictureSources = new Map<string, string>();

  function slideAssetScope(signal: AbortSignal, revision: number, astRevision?: number,
    readSource?: (resource: string) => Promise<{ mime: string; base64: string }>, allowOleDecodeFailure = false,
    playback?: { source: SlideShowSource; visible?: Promise<void> }) {
    const cache = readSource ? new Map<string, string>() : slidePictureSources;
    const verify = () => {
      signal.throwIfAborted();
      if (playback) {
        playback.source.signal.throwIfAborted();
        return;
      }
      const current = host.version();
      if (current?.revision !== revision || astRevision !== undefined && current.astRevision !== astRevision) {
        throw new DOMException('The slide revision changed while rendering.', 'AbortError');
      }
    };
    return createSlideAssets(signal, async resource => {
      const asset = await (readSource ? readSource(resource) : host.read(resource, revision, signal));
      return 'data:' + asset.mime + ';base64,' + asset.base64;
    }, verify, cache, allowOleDecodeFailure, playback);
  }

  function picture(resource: string, effects?: Fields[], fallback?: string, place?: (url: string) => string) {
    const image = element('img', 'preview-image');
    const { signal } = slideMediaRequests;
    const resolve = (source: string) => {
      if (!effects?.length) return host.pictureUrl(source);
      const key = JSON.stringify([source, effects]);
      const cached = pictureVariants.get(key);
      if (cached) return cached;
      const adjusted = host.pictureUrl(source).then(url => renderSlidePictureEffects(url, effects));
      pictureVariants.set(key, adjusted);
      adjusted.catch(() => {
        if (pictureVariants.get(key) === adjusted) pictureVariants.delete(key);
      });
      if (pictureVariants.size > 12) {
      const oldest = pictureVariants.keys().next();
      if (!oldest.done) pictureVariants.delete(oldest.value);
    }
      return adjusted;
    };
    const set = (url: string) => { if (!signal.aborted) image.src = place?.(url) || url };
    const retry = () => {
      if (signal.aborted) return;
      if (fallback) void resolve(fallback).catch(() => host.pictureUrl(fallback)).then(set).catch(() => {});
      else if (effects?.length) void host.pictureUrl(resource).then(set).catch(() => {});
    };
    if (fallback) image.addEventListener('error', retry, { once: true });
    void resolve(resource).then(set).catch(retry);
    return image;
  }

  // Only a file returned by this document's own picker is authorized. Reading
  // a linked shape, reopening a deck or starting playback never follows a URI.
  function rememberLinkedVideo(file: OfficeFile, expected?: string): string {
    slideMediaRequests.signal.throwIfAborted();
    const url = new URL('file:///');
    url.pathname = file.path;
    if (expected && url.href !== expected) {
      throw new Error(local(['请选择链接指向的原视频', 'Choose the original linked video']));
    }
    const next = URL.createObjectURL(new Blob([decodeBase64(file.base64)], { type: file.mime }));
    const previous = selectedVideoFiles.get(url.href);
    selectedVideoFiles.set(url.href, next);
    if (previous) URL.revokeObjectURL(previous);
    return url.href;
  }

  function slideMediaUrl(resource: string, show?: SlideShowSource): Promise<string> {
    const key = resource.replace(/^echo-resource:/u, '');
    const cache = show?.media ?? slideMediaSources;
    const existing = cache.get(key);
    if (existing) return existing.ready;
    const signal = show?.signal ?? slideMediaRequests.signal;
    if (signal.aborted) return Promise.reject(abortReason(signal));
    const asset = show ? show.read(key)
      : host.read(key, host.version()?.revision, signal);
    const ready = asset.then(({ mime, base64 }) => {
      signal.throwIfAborted();
      if (!/^(?:audio|video)\//iu.test(mime) && mime !== 'text/vtt') {
        throw new Error(local(['此部件没有可播放的媒体类型', 'This part has no playable media type']));
      }
      const bytes = decodeBase64(base64);
      source.blob = new Blob([bytes], { type: mime });
      const url = URL.createObjectURL(source.blob);
      source.url = url;
      return url;
    }).catch((error: unknown) => {
      if (cache.get(key) === source) cache.delete(key);
      throw error;
    });
    const source: { url?: string; blob?: Blob; ready: Promise<string> } = { ready };
    cache.set(key, source);
    return ready;
  }
  function reset(): void {
    slideMediaRequests.abort();
    for (const { url } of slideMediaSources.values()) if (url) URL.revokeObjectURL(url);
    slideMediaSources.clear();
    slidePictureSources.clear();
    pictureVariants.clear();
  }

  return {
    picture,
    assets: slideAssetScope,
    media: slideMediaUrl,
    link: rememberLinkedVideo,
    linked: (url: string) => selectedVideoFiles.get(url),
    get signal() { return slideMediaRequests.signal },
    async exportMedia(id: string) {
      const url = await slideMediaUrl(id);
      const media = slideMediaSources.get(id.replace(/^echo-resource:/u, ''));
      if (!media?.blob || media.url !== url) throw new Error(local(['媒体版本已失效', 'The media version expired']));
      return { url, blob: media.blob };
    },
    reset() {
      reset();
      slideMediaRequests = new AbortController();
    },
    dispose() {
      reset();
      for (const url of selectedVideoFiles.values()) URL.revokeObjectURL(url);
      selectedVideoFiles.clear();
    },
  };
}
