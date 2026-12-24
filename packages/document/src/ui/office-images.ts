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
import { element } from '@mokrew/workbench/ui/elements';

type PictureSource = (resource: string) => Promise<string>;

export function documentImages(
  fetch: (id: string, revision?: number) => Promise<{ mime: string; base64: string }>,
  revision: () => number | undefined,
) {
  let generation = 0;
  const pictures = new Map<string, Promise<string>>();
  const url: PictureSource = resource => {
    const id = resource.replace(/^echo-resource:/u, '');
    const cached = pictures.get(id);
    if (cached) return cached;
    const version = revision();
    const pending = fetch(id, version).then(asset => {
      if (version !== revision() || pictures.get(id) !== pending) {
        throw new DOMException('The picture is from an older revision.', 'AbortError');
      }
      return 'data:' + asset.mime + ';base64,' + asset.base64;
    }).catch((error: unknown) => {
      if (pictures.get(id) === pending) pictures.delete(id);
      throw error;
    });
    pictures.set(id, pending);
    return pending;
  };
  function picture(resource: string, width?: number, height?: number, fallback?: string) {
    const owner = generation;
    const image = element('img', 'preview-image');
    if (width) image.width = width;
    if (height) image.height = height;
    const set = (value: string) => { if (owner === generation) image.src = value };
    const retry = (error: unknown) => {
      if (owner === generation && fallback && !(error instanceof DOMException && error.name === 'AbortError')) {
        void url(fallback).then(set).catch(() => {});
      }
    };
    if (fallback) image.addEventListener('error', retry, { once: true });
    void url(resource).then(set).catch(retry);
    return image;
  }
  return {
    url, picture,
    ready: () => Promise.allSettled(pictures.values()),
    clear() { generation++; pictures.clear() },
  };
}
