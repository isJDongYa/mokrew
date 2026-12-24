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
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parsedXlsxXmlPart, type XlsxSourceSpan, type XlsxXmlPart } from '../ast/xmlPart.js';

export function readXlsxXmlPart(path: string, entries: Pick<ReadonlyMap<string, Uint8Array>, 'get'>): XlsxXmlPart {
  const bytes = entries.get(path);
  if (!bytes) throw new Error(`Missing XLSX XML part: ${path}`);
  const spans = new WeakMap<object, XlsxSourceSpan>();
  const source = decodeOoxmlXmlSource(bytes);
  const tree = parseOoxmlXml(source, path, { locations: spans });
  const { declaration } = tree;
  const encoding = declaration?.encoding?.toUpperCase();
  const utf16 = bytes[0] === 0xff || bytes[0] === 0xfe || bytes[0] === 0 || bytes[1] === 0;
  if (encoding && encoding !== (utf16 ? 'UTF-16' : 'UTF-8')) {
    throw new Error(`Unsupported or inconsistent XML encoding in ${path}: ${encoding}`);
  }
  if (tree.children.some((child: { kind: string }) => child.kind === 'doctype')) {
    throw new Error(`Document type declarations are forbidden in XLSX XML parts: ${path}`);
  }
  return parsedXlsxXmlPart(path, tree, bytes, spans);
}
