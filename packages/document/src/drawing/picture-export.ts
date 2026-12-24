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
const rasterFormats = Object.freeze({ 'image/png': 'png', 'image/jpeg': 'jpg', 'image/webp': 'webp' });

function rasterFormat(value: string): value is keyof typeof rasterFormats {
  return Object.hasOwn(rasterFormats, value);
}

export function pictureExportNames(items: readonly { name?: string; part: string }[],
  options: { format?: unknown; names?: unknown; prefix?: unknown; start?: unknown; interval?: unknown }) {
  const { format = 'source', names = 'original', prefix = '', start = 1, interval = 1 } = options;
  if (typeof format !== 'string' || format !== 'source' && !rasterFormat(format)) {
    throw new TypeError('Unsupported picture export format');
  }
  if (names !== 'original' && (names !== 'numbered' || typeof prefix !== 'string' || !prefix.trim())) {
    throw new TypeError('Enter a prefix for the numbered image names');
  }
  const valid = (value: unknown): value is number => typeof value === 'number' && Number.isInteger(value)
    && value >= 1 && value <= 999999;
  if (!valid(start) || !valid(interval)) throw new RangeError('Start and interval must be integers between 1 and 999999');
  const filenames = new Set<string>();
  return items.map(({ name, part }, index) => {
    const extension = format === 'source' ? part.match(/\.[a-z0-9]{1,8}$/iu)?.[0] ?? ''
      : '.' + rasterFormats[format];
    const display = (name ?? '').replace(/\.(?:png|jpe?g|gif|svg|bmp|tiff?|webp|emf|wmf)$/iu, '');
    const stem = names === 'numbered' ? safeName(String(prefix)) + '-' + String(start + index * interval).padStart(2, '0')
      : safeName(display);
    let filename = stem + extension;
    for (let i = 2; filenames.has(filename.toLowerCase()); i++) filename = stem + '-' + i + extension;
    filenames.add(filename.toLowerCase());
    return filename;
  });
}

function safeName(name: string) {
  const safe = name.normalize('NFC').replace(/[\x00-\x1f\x7f\/:*?"<>|]/gu, '_')
    .trim().replace(/^[.]+|[.\s]+$/gu, '').slice(0, 120);
  return !safe || /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/iu.test(safe) ? 'picture' : safe;
}
