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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import type { XmlElement } from './xmlMappedFields.js';

// [MS-XLSX] §§2.5.3–6. Use the expanded attribute name even when a
// foreign namespace declares the same local name first.
export function onLayoutAttribute(host: XmlElement, attribute: XmlElement['attributes'][number], ignorable: ReadonlySet<string>) {
  const { localName: key, namespaceUri: uri } = attribute.name;
  if (host.name.namespaceUri !== ns.spreadsheetml && host.name.namespaceUri !== ns.strictSpreadsheetml) return;
  const tag = host.name.localName;
  const ac = uri === ns.spreadsheet2010AdditionalCharacteristics;
  let valid: boolean;
  if (ac && key === 'dyDescent') valid = tag === 'sheetFormatPr' || tag === 'row';
  // §2.2.4.9 names font. Excel also emits this flag on the fonts collection.
  else if (ac && key === 'knownFonts') valid = tag === 'fonts' || tag === 'font';
  else if (uri === ns.spreadsheetNumberFormat16 && key === 'formatCode16') valid = tag === 'numFmt';
  else if (uri === ns.spreadsheetMisleadingFormat && key === 'misleadingFormat') valid = tag === 'ignoredError';
  else return;
  if (!valid) throw new Error('Invalid XLSX ' + key + ' host: ' + tag);
  if (ac && !ignorable.has(uri)) throw new Error('XLSX ' + key + ' requires mc:Ignorable');
}

export function layoutBoolean(element: XmlElement | undefined, name: 'knownFonts' | 'misleadingFormat') {
  const uri = name === 'knownFonts' ? ns.spreadsheet2010AdditionalCharacteristics : ns.spreadsheetMisleadingFormat;
  const raw = getOoxmlAttribute(element, uri, name)?.trim();
  if (raw === undefined) return {};
  if (raw === '1' || raw === 'true') return { [name]: true };
  if (raw === '0' || raw === 'false') return { [name]: false };
  throw new Error('XLSX ' + name + ' must be a boolean');
}

export function extendedNumberFormat(element: XmlElement, fallback: string) {
  const raw = getOoxmlAttribute(element, ns.spreadsheetNumberFormat16, 'formatCode16');
  if (raw === undefined) return;
  const formatCode16 = decodeSpreadsheetText(raw);
  if (formatCode16.length > 255) throw new Error('XLSX formatCode16 cannot exceed 255 characters');
  return Object.freeze({ formatCode: fallback, formatCode16 });
}

// Keep the explicit height flag so clearing dyDescent restores the source
// setting. dyDescent=0 also overrides an explicitly false customHeight.
export function heightAttributes(customHeight: boolean, dyDescent?: number) {
  return dyDescent === undefined ? { customHeight } : { dyDescent, customHeight: true, declaredCustomHeight: customHeight };
}

function namespacePrefix(root: XmlElement, uri: string, preferred: string, scopes: XmlElement[] = []) {
  const shadowed = (prefix: string) => scopes.some(e => e.attributes.some(a =>
    a.name.namespaceUri === ns.xmlns && a.name.localName === prefix && a.value !== uri));
  const bindings = root.attributes.filter(a => a.name.namespaceUri === ns.xmlns);
  const existing = bindings.find(a => a.name.prefix === 'xmlns' && a.value === uri && !shadowed(a.name.localName));
  if (existing) return existing.name.localName;
  let prefix = preferred;
  for (let n = 2; shadowed(prefix) || bindings.some(a => a.name.localName === prefix); n++) prefix = preferred + n;
  setOoxmlAttribute(root, ooxmlName('xmlns', prefix, ns.xmlns), uri);
  return prefix;
}

export function ensureExtensionNamespace(root: XmlElement, uri: string = ns.spreadsheet2010AdditionalCharacteristics, preferred = 'x14ac', scopes: XmlElement[] = []) {
  const prefix = namespacePrefix(root, uri, preferred, scopes);
  const raw = getOoxmlAttribute(root, ns.markupCompatibility, 'Ignorable') ?? '';
  const tokens = raw.split(/\s+/u).filter(Boolean);
  if (!tokens.includes(prefix)) {
    const mc = namespacePrefix(root, ns.markupCompatibility, 'mc');
    setOoxmlAttribute(root, ooxmlName(mc, 'Ignorable', ns.markupCompatibility), [...tokens, prefix].join(' '));
  }
  return prefix;
}
