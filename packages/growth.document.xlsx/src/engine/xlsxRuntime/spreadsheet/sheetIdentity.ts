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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute,
  ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { XlsxPackageSource } from '../ast/packageSource.js';
import { markXlsxNodeEdited } from '../ast/workbookAst.js';
import { createXlsxXmlPartDraft, readonlyXlsxXmlParts, type XlsxXmlPart } from '../ast/xmlPart.js';

export const maximumXlsxSheetId = 0xFFFF_FFFF;
const namespace = 'urn:mokrew:xlsx:sheet-identity:1';
const ceilings = new WeakMap<XlsxXmlPart, number>();
type Element = Omit<ReturnType<typeof ooxmlElement>, 'children'> & { children: unknown[] };

function unsignedSheetId(value: unknown): number {
  const number = Number(value);
  return Number.isInteger(number) && number > 0 && number <= maximumXlsxSheetId ? number : 0;
}

function identityExtension(root: Element) {
  const spreadsheet = root.name.namespaceUri;
  const list = firstOoxmlElement(root, spreadsheet, 'extLst');
  const extension = list && childOoxmlElements(list, spreadsheet, 'ext')
    .find((item: Element) => getOoxmlAttribute(item, '', 'uri') === namespace);
  const identity = extension && firstOoxmlElement(extension, namespace, 'sheetIdentity');
  return { list, extension, identity };
}

export function xlsxSheetIdCeiling(root: Element): number {
  const { identity } = identityExtension(root);
  let ceiling = unsignedSheetId(getOoxmlAttribute(identity, '', 'maximumId'));
  const spreadsheet = root.name.namespaceUri;
  for (const container of findOoxmlElements(root, spreadsheet, 'sheets')) {
    for (const sheet of childOoxmlElements(container, spreadsheet, 'sheet')) {
      ceiling = Math.max(ceiling, unsignedSheetId(getOoxmlAttribute(sheet, '', 'sheetId')));
    }
  }
  return ceiling;
}

export function retainXlsxSheetIdCeiling(root: Element, ceiling: number): void {
  let { list, extension, identity } = identityExtension(root);
  if (ceiling <= unsignedSheetId(getOoxmlAttribute(identity, '', 'maximumId'))) return;
  if (!list) {
    list = ooxmlElement(ooxmlName(root.name.prefix, 'extLst', root.name.namespaceUri));
    root.children.push(list);
  }
  if (!extension) {
    extension = ooxmlElement(ooxmlName(list.name.prefix, 'ext', list.name.namespaceUri));
    setOoxmlAttribute(extension, ooxmlName('', 'uri', ''), namespace);
    list.children.push(extension);
  }
  if (!identity) {
    identity = ooxmlElement(ooxmlName('mkSheet', 'sheetIdentity', namespace));
    setOoxmlAttribute(identity, ooxmlName('xmlns', 'mkSheet', OOXML_NAMESPACE.xmlns), namespace);
    extension.children.push(identity);
  }
  setOoxmlAttribute(identity, ooxmlName('', 'maximumId', ''), String(ceiling));
}

export function xlsxWorkbookSheetIdCeiling(ast: { source: XlsxPackageSource }): number {
  const part = ast.source.xmlParts.get(ast.source.workbookPart);
  if (!part) throw new Error('XLSX workbook part AST is missing');
  const cached = ceilings.get(part);
  if (cached !== undefined) return cached;
  const ceiling = xlsxSheetIdCeiling(itemAt(childOoxmlElements(part.tree, undefined, 'workbook'), 0));
  ceilings.set(part, ceiling);
  return ceiling;
}

export function reserveXlsxWorkbookSheetIds<T extends { source: XlsxPackageSource }>(ast: T, ceiling: number): T {
  if (ceiling <= xlsxWorkbookSheetIdCeiling(ast)) return ast;
  const { source } = ast;
  const workbookPart = source.workbookPart;
  const parts = new Map(source.xmlParts);
  const part = parts.get(workbookPart);
    if (!part) throw new Error('Missing XLSX workbook');
    const draft = createXlsxXmlPartDraft(part);
  retainXlsxSheetIdCeiling(itemAt(childOoxmlElements(draft.tree, undefined, 'workbook'), 0), ceiling);
  parts.set(workbookPart, draft.commit());
  const inventory = source.parts.map(part => part.path === workbookPart
    ? Object.freeze({ ...part, meta: markXlsxNodeEdited(part.meta) })
    : part);
  return Object.freeze({ ...ast, source: Object.freeze({ ...source,
    parts: Object.freeze(inventory), xmlParts: readonlyXlsxXmlParts(parts) }) });
}
