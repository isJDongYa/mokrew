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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { XmlElement } from './xmlMappedFields.js';

const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures';
const extensionId = '{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}';

function validate(element: XmlElement, allowed: string[]) {
  if (element.attributes.some(({name}) => name.namespaceUri !== OOXML_NAMESPACE.xmlns
    && (name.namespaceUri || !allowed.includes(name.localName)))
    || element.children.some(node => (node.kind === 'text' || node.kind === 'cdata') && node.value.trim()))
    throw new Error('Invalid XLSX calcFeatures content on ' + element.name.localName);
}

// [MS-XLSX] 2.2.4.11, 2.6.199–200. These names describe the calculator
// that last produced the workbook. They are not a function allow-list.
export function readCalculationFeatures(workbook: XmlElement): readonly string[] | undefined {
  const main = workbook.name.namespaceUri;
  let features: readonly string[] | undefined;
  for (const list of childOoxmlElements(workbook, main, 'extLst')) {
    for (const ext of childOoxmlElements(list, main, 'ext')) {
      const nodes: XmlElement[] = childOoxmlElements(ext, ns, 'calcFeatures');
      const matching = getOoxmlAttribute(ext, '', 'uri')?.toUpperCase() === extensionId;
      if (!matching && !nodes.length) continue;
      if (!matching || features || nodes.length !== 1 || childOoxmlElements(ext, undefined, undefined).length !== 1)
        throw new Error('Invalid or duplicate XLSX workbook calcFeatures extension');
      validate(itemAt(nodes, 0), []);
      const items: XmlElement[] = childOoxmlElements(itemAt(nodes, 0), undefined, undefined);
      if (!items.length) throw new Error('XLSX calcFeatures requires at least one feature');
      features = Object.freeze(items.map(item => {
        validate(item, ['name']);
        const name = getOoxmlAttribute(item, '', 'name');
        if (item.name.namespaceUri !== ns || item.name.localName !== 'feature' || name === undefined
          || childOoxmlElements(item, undefined, undefined).length)
          throw new Error('Invalid XLSX calcFeatures feature or missing name');
        return name;
      }));
    }
  }
  return features;
}
