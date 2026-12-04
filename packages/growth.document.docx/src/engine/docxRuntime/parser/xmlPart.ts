import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { parsedDocxXmlPart, type DocxArchiveReader, type DocxXmlPart } from '../ast/xmlPart.js';

const sourceCharacters = new WeakMap<DocxXmlPart['tree'], number>();

export function docxXmlSourceCharacters(part: DocxXmlPart) {
  return sourceCharacters.get(part.tree);
}

export function readDocxXmlPart(path: string, entries: DocxArchiveReader): DocxXmlPart;
export function readDocxXmlPart(path: string, entries: DocxArchiveReader, maxSourceCharacters: number | undefined): DocxXmlPart | undefined;
export function readDocxXmlPart(path: string, entries: DocxArchiveReader, maxSourceCharacters?: number) {
  const bytes = entries.get(path);
  const source = bytes === undefined ? readArchiveText(entries, path) : decodeOoxmlXmlSource(bytes);
  if (maxSourceCharacters !== undefined && (!source || source.length > maxSourceCharacters)) return undefined;
  const locations = new WeakMap<object, { start: number; end: number }>();
  const tree = parseOoxmlXml(source, path, { locations });
  sourceCharacters.set(tree, source.length);
  return parsedDocxXmlPart(path, tree, locations, bytes);
}
