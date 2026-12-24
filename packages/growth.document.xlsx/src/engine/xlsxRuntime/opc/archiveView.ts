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
import type { XlsxXmlPart } from '../ast/xmlPart.js';
import { xlsxXmlPartReader } from './partTrees.js';
import { xlsxXmlPartBytes } from './xmlPartBytes.js';

export function xlsxArchiveView(resources: ReadonlyMap<string, Uint8Array>, xmlParts: ReadonlyMap<string, XlsxXmlPart>): ReadonlyMap<string, Uint8Array> {
  const paths = new Set([...resources.keys(), ...xmlParts.keys()]);
  const compiled = new Map<string, Uint8Array>();
  const read = (path: string) => {
    const resource = resources.get(path);
    const part = xmlParts.get(path);
    if (!part || !part.modified && resource) return resource;
    let bytes = compiled.get(path);
    if (bytes === undefined) {
      bytes = xlsxXmlPartBytes(part);
      compiled.set(path, bytes);
    }
    return bytes;
  };
  const entries = function* (): Generator<[string, Uint8Array], undefined, void> {
    for (const path of paths) {
      const bytes=read(path);
      if (bytes) yield [path,bytes];
    }
    return undefined;
  };
  return Object.freeze({
    size: paths.size,
    has: (path: string) => paths.has(path),
    get: read,
    keys: () => paths.values(),
    entries,
    *values(): Generator<Uint8Array, undefined, void> {
      for (const [,bytes] of entries()) yield bytes;
      return undefined;
    },
    [Symbol.iterator]: entries,
    [xlsxXmlPartReader]: (path: string) => xmlParts.get(path)?.tree,
    forEach(visit: (bytes: Uint8Array, path: string, map: ReadonlyMap<string, Uint8Array>) => void, receiver?: unknown) {
      for (const [path, bytes] of entries()) visit.call(receiver, bytes, path, this);
    },
  });
}
