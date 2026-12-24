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
import { itemAt } from '@mokrew/contracts/field-values';
import { PdfObjectParser } from '@mokrew/document/pdf/syntax/objectParser/pdfObjectParser';
import { type PdfDictValue, isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';

export function signatureDictionary(entries: PdfDictValue['entries'], capacity: number): PdfDictValue {
  return { kind: 'dict', entries: { ...entries, ByteRange: signingByteRangePlaceholders, Contents: '\0'.repeat(capacity) },
    hexStringKeys: ['Contents'] };
}

export const signingByteRangePlaceholders = [0, 9_876_543_211, 9_876_543_212, 9_876_543_213];

type Token = { start: number; end: number };

function draftTokens(model: PdfDocumentModel, key: string) {
  const bytes: Buffer = model.originalBytes;
  const source = model.objectSources.get(key);
  if (source?.kind !== 'in-use') throw new Error('The generated PDF signature dictionary has no native byte offsets.');
  const offset = source.objectSpan.startOffset;
  const text = bytes.toString('latin1', offset, source.objectSpan.endOffset);
  const header = /^\d+\s+\d+\s+obj\b/u.exec(text);
  if (!header) throw new Error('The PDF signature object header is invalid.');
  const parser = new PdfObjectParser(text, header[0].length);
  parser.skipTrivia();
  if (!text.startsWith('<<', parser.position())) throw new Error('The PDF signature object is not a dictionary.');
  parser.index += 2;
  const tokens = new Map<string, Token>();
  while (!parser.eof() && !text.startsWith('>>', parser.position())) {
    const name = parser.readValue();
    if (!isPdfName(name) || tokens.has(name.value)) throw new Error('The generated signature dictionary is ambiguous.');
    parser.skipTrivia();
    const start = parser.position();
    parser.readValue();
    tokens.set(name.value, { start: offset + start, end: offset + parser.position() });
  }
  return tokens;
}

export function preparePdfSigningDraft(model: PdfDocumentModel, key: string, capacity: number) {
  const bytes: Buffer = model.originalBytes;
  const tokens = draftTokens(model, key);
  const range = tokens.get('ByteRange');
  const contents = tokens.get('Contents');
  const template = '[' + signingByteRangePlaceholders.join(' ') + ']';
  if (!range || !contents || bytes.toString('ascii', range.start, range.end) !== template
    || bytes.toString('ascii', contents.start, contents.end) !== '<' + '0'.repeat(capacity * 2) + '>')
    throw new Error('The generated signature reservation is invalid.');
  const byteRange = [0, contents.start, contents.end, bytes.length - contents.end];
  const filled = '[0 ' + byteRange.slice(1).map(size => String(size).padStart(10, '0')).join(' ') + ']';
  if (filled.length !== template.length || itemAt(byteRange, 3) <= 0) throw new Error('The PDF is too large for the signature range.');
  bytes.write(filled, range.start, filled.length, 'ascii');
  return {
    parts: [bytes.subarray(0, contents.start), bytes.subarray(contents.end)],
    byteRange,
    write(cms: Buffer): void {
      if (!cms.length || cms.length > capacity) throw new Error('The certificate chain exceeds the reserved PDF signature space.');
      const hex = cms.toString('hex');
      bytes.write(hex, contents.start + 1, hex.length, 'ascii');
    },
  };
}
