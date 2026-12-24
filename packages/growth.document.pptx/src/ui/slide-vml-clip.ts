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
import { isList, numeric, object, records } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

const namespace = 'http://www.w3.org/2000/svg';
type Region = { host: HTMLElement; width: number; height: number; x: number; y: number };

export function slideVmlClipRegion(shape: Fields, region: Region): Region {
  let result = region;
  for (const clip of records(shape.legacyVmlClips)) {
    const box = object(clip.bounds);
    const width = numeric(box.width), height = numeric(box.height);
    const x = numeric(box.x), y = numeric(box.y);
    if (!(width > 0 && height > 0) || !isList(clip.outlines) || !clip.outlines.length) continue;
    const wrapper = document.createElement('div');
    wrapper.dataset.legacyVmlGroupClip = '';
    const id = 'vml-clip-' + crypto.randomUUID();
    Object.assign(wrapper.style, { position: 'absolute', left: (x - result.x) / result.width * 100 + '%',
      top: (y - result.y) / result.height * 100 + '%', width: width / result.width * 100 + '%',
      height: height / result.height * 100 + '%', clipPath: 'url(#' + id + ')' });
    const svg = document.createElementNS(namespace, 'svg');
    svg.setAttribute('width', '0');
    svg.setAttribute('height', '0');
    svg.setAttribute('aria-hidden', 'true');
    svg.style.position = 'absolute';
    const defs = document.createElementNS(namespace, 'defs');
    const mask = document.createElementNS(namespace, 'clipPath');
    mask.id = id;
    mask.setAttribute('clipPathUnits', 'objectBoundingBox');
    for (const outline of clip.outlines) {
      if (typeof outline !== 'string') continue;
      const path = document.createElementNS(namespace, 'path');
      path.setAttribute('d', outline);
      mask.append(path);
    }
    defs.append(mask);
    svg.append(defs);
    wrapper.append(svg);
    result.host.append(wrapper);
    result = { host: wrapper, width, height, x, y };
  }
  return result;
}
