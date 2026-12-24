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
import { readFileSync } from 'node:fs';
import { parsePdfToUnicodeCMap } from './pdfToUnicodeCmap.js';

const collections = new Set(['CNS1','GB1','Japan1','KR','Korea1']);
const mappings = new Map<string, (cid: number) => string | undefined>();
const unicodeMaps = new Map<string, ReturnType<typeof parsePdfToUnicodeCMap>>();

export function pdfPredefinedToUnicode(name: string) {
  const ordering = /^Adobe-(CNS1|GB1|Japan1|KR|Korea1)-UCS2$/u.exec(name)?.[1];
  if (!ordering) return undefined;
  if (!unicodeMaps.has(name)) {
    const asset = new URL('../../../../assets/adobe-pdf-cid/' + name, import.meta.url);
    unicodeMaps.set(name,parsePdfToUnicodeCMap({kind:'stream',data:readFileSync(asset),dict:{kind:'dict',entries:{}}}));
  }
  return unicodeMaps.get(name);
}

export function pdfAdobeCidUnicode(registry: unknown, ordering: unknown) {
  if (registry !== 'Adobe' || typeof ordering !== 'string' || !collections.has(ordering)) return;
  let map = mappings.get(ordering);
  if (!map) {
    const parsed = pdfPredefinedToUnicode('Adobe-' + ordering + '-UCS2');
    map = cid => Number.isInteger(cid) && cid >= 0 && cid <= 65535
      ? parsed?.get(cid.toString(16).toUpperCase().padStart(4,'0')) : undefined;
    mappings.set(ordering,map);
  }
  return map;
}
