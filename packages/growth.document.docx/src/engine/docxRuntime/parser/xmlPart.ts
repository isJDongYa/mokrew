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
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { docxStage } from '../diagnostics.js';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { parsedDocxXmlPart, type DocxArchiveReader, type DocxXmlPart } from '../ast/xmlPart.js';

type AttributeLocation = { start: number; valueStart: number; valueEnd: number };
type AttributeLocations = WeakMap<object, AttributeLocation>;
const attributes = new WeakMap<DocxXmlPart['tree'], AttributeLocations>();
export const sourceAttributeLocations = (part: DocxXmlPart) => attributes.get(part.tree);

const sourceCharacters = new WeakMap<DocxXmlPart['tree'], number>();

export function docxXmlSourceCharacters(part: DocxXmlPart) {
  return sourceCharacters.get(part.tree);
}

export function readDocxXmlPart(path: string, entries: DocxArchiveReader): DocxXmlPart;
export function readDocxXmlPart(path: string, entries: DocxArchiveReader, maxSourceCharacters: number | undefined): DocxXmlPart | undefined;
export function readDocxXmlPart(path: string, entries: DocxArchiveReader, maxSourceCharacters?: number) {
  const bytes = entries.get(path);
  const source = bytes === undefined ? readArchiveText(entries as OoxmlArchiveEntries, path) : decodeOoxmlXmlSource(bytes);
  if (maxSourceCharacters !== undefined && (!source || source.length > maxSourceCharacters)) return undefined;
  const locations = new WeakMap<object, { start: number; end: number }>();
  docxStage('read-xml', path);
  const attributeLocations = new WeakMap<object, AttributeLocation>();
  const tree = parseOoxmlXml(source, path, { locations, attributeLocations });
  attributes.set(tree, attributeLocations);
  sourceCharacters.set(tree, source.length);
  return parsedDocxXmlPart(path, tree, locations, bytes);
}
