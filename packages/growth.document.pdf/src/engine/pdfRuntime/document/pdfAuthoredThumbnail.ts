import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { createPdfImageEncodingContext } from '../content/pdfStreamContexts.js';
import { encodePdfImageStreamAsPng } from '../image/pdfImageEncoding.js';
import { pdfIntegerValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

export const pdfThumbnailPixelLimit = 1024 * 1024;

export function pdfThumbnailSource(document: PdfDocumentModel, value: unknown, embeddedOnly = false) {
  const thumbnail = document.resolve(value);
  if (!isPdfStream(thumbnail) || embeddedOnly && (thumbnail.dict.entries.F != null
    || thumbnail.data.length > 4 * 1024 * 1024)) return undefined;
  const { entries } = thumbnail.dict;
  const width = pdfIntegerValue(document.resolve(entries.Width));
  const height = pdfIntegerValue(document.resolve(entries.Height));
  if (!width || !height || width <= 0 || height <= 0 || width * height > pdfThumbnailPixelLimit) return undefined;
  return { thumbnail, width, height };
}

export function readPdfThumbnail(document: PdfDocumentModel, value: unknown, environmentBonds: PdfEnvironment | undefined,
  resources?: unknown, embeddedOnly = false) {
  const source = pdfThumbnailSource(document, value, embeddedOnly);
  if (!source) return undefined;
  const { thumbnail, width, height } = source;
  const keys = ['Width','Height','ColorSpace','BitsPerComponent','Decode','Filter','DecodeParms','F','FFilter','FDecodeParms'];
  const entries = Object.fromEntries(keys.filter(key => Object.hasOwn(thumbnail.dict.entries,key))
    .map(key => [key,thumbnail.dict.entries[key]]));
  const image = {...thumbnail,dict:{kind:'dict',entries}};
  const context = createPdfImageEncodingContext(document.objects,environmentBonds,resources as Parameters<typeof createPdfImageEncodingContext>[2]);
  return {width,height,bytes:encodePdfImageStreamAsPng(context,image as Parameters<typeof encodePdfImageStreamAsPng>[1])};
}
