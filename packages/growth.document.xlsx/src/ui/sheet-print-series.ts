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
import type { Fields } from '@mokrew/contracts/field-values';

export type PrintSource = {
  revision: number;
  valid(): boolean;
  read(fields: Fields, signal: AbortSignal): Promise<{ document: { revision: number }; content: Fields }>;
};

// The editor and the service may observe an edit at different times.
export function sheetPrintReader(source: PrintSource, changed: string) {
  function check(signal: AbortSignal, revision = source.revision) {
    signal.throwIfAborted();
    if (!source.valid() || revision !== source.revision) throw new Error(changed);
  }
  async function read(fields: Fields, signal: AbortSignal) {
    check(signal);
    const result = await source.read(fields, signal);
    check(signal, result.document.revision);
    return result.content;
  }
  return { read, check };
}

type Read = (fields: Fields) => Promise<Fields>;

// Page one carries the page count. Reuse it when the requested output
// includes it, and leave all other pages lazy for ranges and duplex jobs.
export async function sheetPrintSeries(read: Read, sheet: string, range?: string) {
  const fetchPage = (page: number) =>
    read({ view: 'print', sheet, page, ...(range ? { range } : {}) });
  const first = await fetchPage(1);
  if (typeof first.count !== 'number' || !Number.isSafeInteger(first.count) || first.count < 0)
    throw new Error('Invalid worksheet print page count');
  return { count: first.count, page: (index: number) => index === 1 ? Promise.resolve(first) : fetchPage(index) };
}
