import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parsedXlsxXmlPart, type XlsxSourceSpan, type XlsxXmlPart } from '../ast/xmlPart.js';

export function readXlsxXmlPart(path: string, entries: Pick<ReadonlyMap<string, Uint8Array>, 'get'>): XlsxXmlPart {
  const bytes = entries.get(path);
  if (!bytes) throw new Error(`Missing XLSX XML part: ${path}`);
  const spans = new WeakMap<object, XlsxSourceSpan>();
  const tree = parseOoxmlXml(decodeOoxmlXmlSource(bytes), path, { locations: spans });
  return parsedXlsxXmlPart(path, tree, bytes, spans);
}
