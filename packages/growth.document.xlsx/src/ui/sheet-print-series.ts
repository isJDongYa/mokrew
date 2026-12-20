import type { Fields } from '@mokrew/contracts/field-values';
import type { resolveSheetPaper } from './sheet-print-view.js';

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

type Paper = Parameters<typeof resolveSheetPaper>[0];
type Read = (fields: Fields) => Promise<Fields>;

// Page one carries the page count. Reuse it when the requested output
// includes it, and leave all other pages lazy for ranges and duplex jobs.
export async function sheetPrintSeries(read: Read, sheet: string, range?: string) {
  const fetchPage = async (page: number) =>
    await read({ view: 'print', sheet, page, ...(range ? { range } : {}) }) as unknown as Paper;
  const first = await fetchPage(1);
  return { count: first.count, page: (index: number) => index === 1 ? Promise.resolve(first) : fetchPage(index) };
}
