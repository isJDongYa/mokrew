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
import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { createPdfImageEncodingContext } from '../content/pdfStreamContexts.js';
import { encodePdfImageStreamAsPng } from '../image/pdfImageEncoding.js';
import { pdfIntegerValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfDictValue, type PdfStreamValue, type PdfValue, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

export const pdfThumbnailPixelLimit = 1024 * 1024;

export function pdfThumbnailSource(document: PdfDocumentModel, value: PdfValue | undefined, embeddedOnly = false) {
  const thumbnail = document.resolve(value);
  if (!isPdfStream(thumbnail) || embeddedOnly && (thumbnail.dict.entries.F != null
    || thumbnail.data.length > 4 * 1024 * 1024)) return undefined;
  const { entries } = thumbnail.dict;
  const width = pdfIntegerValue(document.resolve(entries.Width));
  const height = pdfIntegerValue(document.resolve(entries.Height));
  if (!width || !height || width <= 0 || height <= 0 || width * height > pdfThumbnailPixelLimit) return undefined;
  return { thumbnail, width, height };
}

export function readPdfThumbnail(document: PdfDocumentModel, value: PdfValue | undefined, environmentBonds: PdfEnvironment | undefined,
  resources?: PdfDictValue, embeddedOnly = false) {
  const source = pdfThumbnailSource(document, value, embeddedOnly);
  if (!source) return undefined;
  const { thumbnail, width, height } = source;
  const keys = ['Width','Height','ColorSpace','BitsPerComponent','Decode','Filter','DecodeParms','F','FFilter','FDecodeParms'];
  const entries: Record<string, PdfValue> = {};
  for (const key of keys) {
    const field = thumbnail.dict.entries[key];
    if (Object.hasOwn(thumbnail.dict.entries, key) && field !== undefined) entries[key] = field;
  }
  const image: PdfStreamValue = {...thumbnail,dict:{kind:'dict',entries}};
  const context = createPdfImageEncodingContext(document.objects,environmentBonds,resources);
  return {width,height,bytes:encodePdfImageStreamAsPng(context,image)};
}
