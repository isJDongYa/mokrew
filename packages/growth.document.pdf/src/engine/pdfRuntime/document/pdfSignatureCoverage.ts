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
import { numbers } from '@mokrew/contracts/field-values';
import { sourceOffset } from './pdfObjectStreams.js';
import { isBox } from '@mokrew/contracts/pdf-values';
import { PdfObjectParser } from '@mokrew/document/pdf/syntax/objectParser/pdfObjectParser';
import { isPdfDict, isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type ByteRange = [start: number, length: number, next: number, tail: number];
type Span = { startOffset: number; endOffset: number };
type Revision = { index: number; startOffset: number };
const objectHeader = /^[\0\t\n\f\r ]*\d+[\0\t\n\f\r ]+\d+[\0\t\n\f\r ]+obj\b/;
export type PdfSignatureCoverage = {
  byteRange: ByteRange;
  end: number;
  revision: number;
  laterRevisions: number;
  trailingUnsignedBytes: boolean;
  contents: Buffer;
};

export function declaredPdfSignatureByteRange(value: unknown): number[] | undefined {
  return numbers(value) && value.every(Number.isSafeInteger) ? value : undefined;
}

function signatureContents(bytes: Buffer, { startOffset, endOffset }: Span) {
  const object = bytes.toString('latin1', startOffset, endOffset);
  const header = objectHeader.exec(object);
  if (!header) return undefined;
  const parser = new PdfObjectParser(object, header[0].length);
  parser.skipTrivia();
  if (!object.startsWith('<<', parser.position())) return undefined;
  parser.index += 2;
  let contents: { start: number; end: number; bytes: Buffer } | undefined;
  const names = new Set<string>();
  try {
    while (!parser.eof()) {
      if (object.startsWith('>>', parser.position())) return contents;
      const name = parser.readValue();
      if (!isPdfName(name) || names.has(name.value)) return undefined;
      names.add(name.value);
      parser.skipTrivia();
      const start = parser.position();
      const value = parser.readValue();
      if (name.value !== 'Contents') continue;
      const end = parser.position();
      const token = object.slice(start, end);
      if (typeof value !== 'string' || !/^<[\da-fA-F\0\t\n\f\r ]+>$/.test(token)) return undefined;
      contents = { start: startOffset + start, end: startOffset + end, bytes: Buffer.from(value, 'latin1') };
    }
  } catch { /* An ambiguous source token cannot establish signature coverage. */ }
  return undefined;
}

function hasUnsignedSuffix(bytes: Buffer, end: number) {
  for (let offset = end; offset < bytes.length; offset += 1) {
    const code = bytes[offset];
    if (code !== 0 && code !== 9 && code !== 10 && code !== 12 && code !== 13 && code !== 32) return true;
  }
  return false;
}

function coveredRevision(bytes: Buffer, revisions: Revision[], range: unknown) {
  const declared = declaredPdfSignatureByteRange(range);
  if (!isBox(declared)) return undefined;
  const byteRange = declared;
  const [start, length, next, tail] = byteRange;
  const end = next + tail;
  if (start !== 0 || length <= 0 || next <= length || tail <= 0 || !Number.isSafeInteger(end)
    || end > bytes.length || bytes.toString('ascii', 0, 5) !== '%PDF-') return undefined;
  const footer = bytes.toString('latin1', Math.max(next, end - 2048), end);
  const closing = /(?:^|[\r\n])startxref[\0\t\n\f\r ]+(\d+)[\0\t\n\f\r ]+%%EOF(?:\r\n|\r|\n)?$/.exec(footer);
  if (!closing) return undefined;
  const revision = revisions.find(item => Number(closing[1]) === item.startOffset);
  if (!revision || revision.startOffset >= end
    || (revision.index > 0 && (revisions[revision.index - 1]?.startOffset ?? 0) < end)) return undefined;
  return { byteRange, end, revision };
}

export function pdfSignatureCoverage(
  document: PdfDocumentModel, key: string | undefined, range: unknown, current: PdfDocumentModel = document,
): PdfSignatureCoverage | undefined {
  const bytes: Buffer = current.originalBytes;
  const revisions: Revision[] = current.xref.revisions;
  const scope = coveredRevision(bytes, revisions, range);
  const source = key ? document.objectSources.get(key) : undefined;
  if (!scope || source?.kind !== 'in-use' || source.objectSpan.endOffset > scope.revision.startOffset) return undefined;
  const contents = signatureContents(bytes, source.objectSpan);
  if (!contents || contents.start !== scope.byteRange[1] || contents.end !== scope.byteRange[2]) return undefined;
  return { byteRange: scope.byteRange, end: scope.end, revision: revisions.length - scope.revision.index,
    laterRevisions: scope.revision.index, trailingUnsignedBytes: scope.revision.index === 0 && hasUnsignedSuffix(bytes, scope.end),
    contents: contents.bytes };
}

type FormerObject = { key: string; offset: number; end: number };

// Inspect superseded offsets through the historical xref chain. Ordinary new revisions
// re-publishing an unchanged entry do not create a second signature.
export function formerPdfSignatureObjects(document: PdfDocumentModel): FormerObject[] {
  if (document.xref.revisions.length < 2) return [];
  const visited = new Map<number, string>();
  const boundaries = new Set<number>();
  for (const revision of document.xref.revisions) {
    for (const section of revision.sections) {
      boundaries.add(section.startOffset);
      for (const [key, entry] of section.entries) {
        if (entry.kind !== 'in-use' || !Number.isSafeInteger(entry.offset)
          || entry.offset < 0 || entry.offset >= section.startOffset) continue;
        boundaries.add(entry.offset);
        if (sourceOffset(document.objectSources.get(key)) !== entry.offset) visited.set(entry.offset, key);
      }
    }
  }
  if (!visited.size) return [];
  const bytes: Buffer = document.originalBytes;
  const sorted = [...boundaries].sort((left, right) => left - right);
  const found: FormerObject[] = [];
  for (const [index, start] of sorted.entries()) {
    const key = visited.get(start);
    const limit = sorted[index + 1];
    if (!key || limit === undefined || limit <= start) continue;
    const object = bytes.toString('latin1', start, limit);
    const header = objectHeader.exec(object);
    if (!header) continue;
    try {
      const value = new PdfObjectParser(object, header[0].length).readValue();
      if (!isPdfDict(value) || typeof value.entries.Contents !== 'string') continue;
      const coverage = coveredRevision(bytes, document.xref.revisions, value.entries.ByteRange);
      if (coverage && limit <= coverage.end) found.push({ key, offset: start, end: coverage.end });
    } catch { /* Invalid historical object. */ }
  }
  return found;
}
