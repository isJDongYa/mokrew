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
import type { OoxmlEntrySource } from '@mokrew/document/opc/ooxml/index';
import type { DocxArchiveReader, DocxXmlPart } from '../ast/xmlPart.js';
import { docxXmlPartBytes } from './xmlPartBytes.js';

export function docxArchiveView(resources: DocxArchiveReader, parts: ReadonlyMap<string, DocxXmlPart>,
  nested: readonly { path:string }[] = []): OoxmlEntrySource {
  const children = new Set(nested.map(item => item.path));
  const added = [...parts.keys(),...children].filter(path => !resources.has(path));
  const compiled = new Map<string, Buffer>();
  return {
    size: resources.size + added.length,
    peekXmlTree: path => path === undefined ? undefined : parts.get(path)?.tree,
    *[Symbol.iterator](): Generator<readonly [string, Uint8Array], void, void> {
      for (const path of this.keys()) {
        const bytes = this.get(path);
        if (bytes) yield [path, bytes] as const;
      }
    },
    keys: () => new Set([...resources.keys(), ...added]).keys(),
    has: path => parts.has(path) || children.has(path) || resources.has(path),
    get(path) {
      const part = parts.get(path);
      const source = resources.get(path);
      if (!part || !part.modified && source) return source;
      let bytes = compiled.get(path);
      if (!bytes) {
        bytes = docxXmlPartBytes(part);
        compiled.set(path, bytes);
      }
      return bytes;
    },
  };
}
