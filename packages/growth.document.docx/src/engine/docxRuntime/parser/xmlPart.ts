import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { parsedDocxXmlPart, type DocxArchiveReader } from '../ast/xmlPart.js';

export function readDocxXmlPart(path: string, entries: DocxArchiveReader) {
  const bytes = entries.get(path);
  const source = bytes === undefined ? readArchiveText(entries, path) : decodeOoxmlXmlSource(bytes);
  const locations = new WeakMap<object, { start: number; end: number }>();
  const tree = parseOoxmlXml(source, path, { locations });
  return parsedDocxXmlPart(path, tree, locations, bytes);
}
