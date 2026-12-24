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
import { archiveBudget, hasOoxmlZipSignature, readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { docxStage } from '../diagnostics.js';
import { DocxPartStore } from './partStore.js';

type Limits = Partial<Record<keyof ReturnType<typeof archiveBudget> | 'maxNestedDepth' | 'maxParts', number>>;

export function docxArchiveBudget(limits: Limits = {}) {
  const common = archiveBudget(limits);
  const maxNestedDepth = limits.maxNestedDepth ?? 8;
  const maxParts = limits.maxParts ?? common.maxEntries;
  if (!Number.isSafeInteger(maxNestedDepth) || maxNestedDepth < 0) {
    throw new TypeError('DOCX archive maxNestedDepth must be a nonnegative safe integer');
  }
  if (!Number.isSafeInteger(maxParts) || maxParts <= 0) {
    throw new TypeError('DOCX archive maxParts must be a positive safe integer');
  }
  return { ...common, maxNestedDepth, maxParts };
}

// Count the parent part and the expansion of its nested packages separately.
// Only the root store and its compressed slices survive this check. Child
// documents are never activated or published as writable sessions here.
export function readDocxArchive(bytes: Uint8Array, limits: Limits | undefined,
  signal: AbortSignal | undefined, onCompressedPart: Parameters<typeof readOoxmlArchive>[3]) {
  const budget = docxArchiveBudget(limits);
  let entries = 0, parts = 0, total = 0;
  function check(metric:string, value:number, maximum:number, path:string) {
    if (value > maximum) {
      throw Object.assign(new Error('DOCX '+metric+' limit exceeded for '+path+': '+value+' > '+maximum),
        { code:'docx-resource-limit', part:path, value, maximum });
    }
  }
  function inspect(input:Uint8Array, depth:number, prefix:string) {
    signal?.throwIfAborted();
    check('nested depth', depth, budget.maxNestedDepth, prefix);
    if (depth) {
      docxStage('nested-archive', depth);
      signal?.throwIfAborted();
    }
    const store = new DocxPartStore();
    try {
      const sizes = new Map<string, number>();
      readOoxmlArchive(input, budget, undefined, depth ? undefined : onCompressedPart, store, (name, size, key) => {
        signal?.throwIfAborted();
        check('entry count', ++entries, budget.maxEntries, prefix+name);
        total += size;
        check('total size', total, budget.maxTotalUncompressedBytes, prefix+name);
        // Interleaved physical entries consume one logical slot. Check the
        // combined size before inflating each piece, even in reverse order.
        const previous = sizes.get(key);
        if (previous === undefined) check('logical part count', ++parts, budget.maxParts, prefix+name);
        const bytes = (previous ?? 0) + size;
        check('part size', bytes, budget.maxPartUncompressedBytes, prefix+name);
        sizes.set(key, bytes);
      });
    } catch (error) {
      signal?.throwIfAborted();
      // Keep unparseable or non-OPC attachments opaque, as before. Budget
      // failures, including the per-part and piece limits, always reject.
      if (!depth || !(error instanceof Error) || /limit exceeded/u.test(error.message)) throw error;
      return store;
    }
    for (const path of store.keys()) {
      signal?.throwIfAborted();
      if (store.accepts(path)) continue; // Keep lazy raster images compressed.
      const raw = store.get(path);
      if (!raw) throw new Error('Missing DOCX archive entry: ' + path);
      const child = raw[0] === 0xd0 && raw[1] === 0xcf ? readOfficeFileAttachment(raw)?.bytes : raw;
      if (child && hasOoxmlZipSignature(child)) inspect(child, depth+1, prefix+path+'!/');
    }
    return store;
  }
  return inspect(bytes, 0, '');
}
