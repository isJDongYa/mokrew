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
import { itemAt } from '@mokrew/contracts/field-values';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import type { Tab } from '@mokrew/workbench/workbench';
import { element, icon } from '@mokrew/workbench/ui/elements';
import { invoke, fileInspection, type InspectedFile } from '@mokrew/workbench/ui/panel-tools';
import type { Workbench } from './web.js';

export type MarkdownFile = Pick<Tab, 'resource' | 'workspaceId' | 'sessionId' | 'homeWorkspaceId'>;

function localReference(value: string | null): string | undefined {
  const link = value?.trim();
  if (link && !/^(?:[/\\#?]|[a-z][a-z\d+.-]*:)/iu.test(link)) return link;
  return undefined;
}

function videoReference(link: string): boolean {
  try {
    const pathname = decodeURIComponent(link.split(/[?#]/u, 1)[0] ?? '');
    return /\.(?:mp4|m4v|webm|ogv)$/iu.test(pathname);
  } catch { return false }
}

export function bindMarkdownAssets(app: Workbench, body: DocumentFragment, file?: MarkdownFile): () => void {
  const controller = new AbortController();
  const { signal } = controller;
  const urls = new Set<string>();
  const players = new Set<HTMLVideoElement>();
  const images = new Map<string, Promise<string>>();
  const inputFor = (path: string, preview: boolean) => ({ path, relativeTo: file?.resource, preview });

  function objectUrl(file: InspectedFile): string {
    if (!file.mime || file.base64 === undefined) throw new Error(app.tr('resourceUnavailable'));
    const bytes = decodeBase64(file.base64);
    const url = URL.createObjectURL(new Blob([bytes], { type: file.mime }));
    urls.add(url);
    return url;
  }
  function imagePreview(path: string): Promise<string> {
    const existing = images.get(path);
    if (existing) return existing;
    const pending = invoke(app, 'file_inspect', { ...inputFor(path, true), workspaceOnly: true }, file?.workspaceId, signal).then(result => {
      signal.throwIfAborted();
      const preview = fileInspection(result);
      if (preview.kind !== 'image') throw new Error(app.tr('imageLoadFailed'));
      return objectUrl(preview);
    });
    images.set(path, pending);
    return pending;
  }
  function loadImage(image: HTMLImageElement, reference: string): void {
    const hash = reference.indexOf('#');
    const suffix = hash < 0 ? '' : reference.slice(hash);
    const path = itemAt(reference.split(/[?#]/u, 1), 0);
    image.removeAttribute('src');
    void imagePreview(path).then(url => {
      if (!signal.aborted) image.src = url + suffix;
    }).catch(() => {
      if (!signal.aborted) image.title = app.tr('imageLoadFailed');
    });
  }
  function playVideo(link: HTMLAnchorElement, file: InspectedFile): void {
    const url = objectUrl(file);
    const video = element('video', 'markdown-local-video');
    video.controls = true;
    video.playsInline = true;
    video.preload = 'metadata';
    video.setAttribute('aria-label', file.name);
    const cover = link.querySelector('img')?.getAttribute('src');
    if (cover) video.poster = cover;
    video.addEventListener('error', () => {
      if (signal.aborted) return;
      video.replaceWith(link);
      video.removeAttribute('src');
      players.delete(video);
      urls.delete(url);
      URL.revokeObjectURL(url);
      app.alert(app.tr('localVideoFailed'));
    }, { once: true });
    players.add(video);
    link.replaceWith(video);
    video.src = url;
    video.focus({ preventScroll: true });
    void video.play().catch(() => {});
  }

  for (const image of body.querySelectorAll('img')) {
    image.loading = 'lazy';
    const reference = localReference(image.getAttribute('src'));
    if (reference && file?.resource) loadImage(image, reference);
  }
  for (const link of body.querySelectorAll<HTMLAnchorElement>('a[href]')) {
    const href = link.getAttribute('href');
    if (href === null || href.startsWith('#')) continue;
    const reference = localReference(href);
    if (!reference || !file?.resource) {
      link.target = '_blank';
      link.rel = 'noreferrer noopener';
      continue;
    }
    const video = videoReference(reference);
    if (video && link.querySelector('img')) {
      link.classList.add('markdown-video-link');
      const play = element('span', 'markdown-video-play');
      play.setAttribute('aria-hidden', 'true');
      play.append(icon('play'));
      link.append(play);
      link.setAttribute('aria-label', app.tr('playLocalVideo'));
    }
    link.addEventListener('click', event => {
      event.preventDefault();
      if (link.getAttribute('aria-busy') === 'true') return;
      link.setAttribute('aria-busy', 'true');
      app.act(async () => {
        try {
          const result = await invoke(app, 'file_inspect', inputFor(reference, video), file.workspaceId, signal);
          if (signal.aborted || !link.isConnected) return;
          const preview = fileInspection(result);
          if (video && preview.kind === 'video') playVideo(link, preview);
          else await app.openPath(preview.path, file.workspaceId, undefined, file);
        } catch (error) {
          if (!signal.aborted) throw error;
        } finally { link.removeAttribute('aria-busy') }
      });
    });
  }
  return () => {
    controller.abort();
    for (const video of players) { video.pause(); video.removeAttribute('src'); video.load() }
    for (const url of urls) URL.revokeObjectURL(url);
  };
}
