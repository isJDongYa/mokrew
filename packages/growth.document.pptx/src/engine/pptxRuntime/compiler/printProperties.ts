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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { type PptxPrintProperties, PPTX_HANDOUT_EXTENSION, PPTX_PRINT_ATTRIBUTES } from '../ast/printProperties.js';
import { elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren } from '../presentation/editorXmlSupport.js';
import { openPptxPresentationPropertiesPart } from '../presentation/presentationPropertiesPart.js';

function writeHandoutOrder(print: OoxmlXmlElement, value: string | undefined) {
  const { prefix, namespaceUri } = print.name;
  const list = firstChildInNamespace(print, 'extLst', namespaceUri);
  const slot = elementChildrenInNamespace(list, 'ext', namespaceUri)
    .find(item => getOoxmlAttribute(item, '', 'uri') === PPTX_HANDOUT_EXTENSION);
  let order = firstChildInNamespace(slot, 'order', PPTX_HANDOUT_EXTENSION);
  if (!order) {
    if (slot) throw new Error('Unrecognized PPTX handout order extension');
    order = ooxmlElement(ooxmlName('mkHandout', 'order', PPTX_HANDOUT_EXTENSION), [
      { name: ooxmlName('xmlns', 'mkHandout', 'http://www.w3.org/2000/xmlns/'), value: PPTX_HANDOUT_EXTENSION },
    ]);
    const extension = ooxmlElement(ooxmlName(prefix, 'ext', namespaceUri), [
      { name: ooxmlName('', 'uri', ''), value: PPTX_HANDOUT_EXTENSION },
    ], [order]);
    if (list) list.children.push(extension);
    else print.children.push(ooxmlElement(ooxmlName(prefix, 'extLst', namespaceUri), [], [extension]));
  }
  setOoxmlAttribute(order, ooxmlName('', 'val', ''), value);
}

function isPrintField(name: string): name is keyof typeof PPTX_PRINT_ATTRIBUTES {
  return Object.hasOwn(PPTX_PRINT_ATTRIBUTES, name);
}

export function writePptxPrintProperties(entries: Map<string, Uint8Array>, values: PptxPrintProperties, fields: readonly string[]) {
  const part = openPptxPresentationPropertiesPart(entries);
  const { settings, profile } = part;
  const namespace = profile.presentationml;
  let print = firstChildInNamespace(settings, 'prnPr', namespace);
  if (!print) {
    print = ooxmlElement(ooxmlName(settings.name.prefix, 'prnPr', namespace));
    insertBeforeNamedChildren(settings, print, ['showPr', 'clrMru', 'extLst']);
  }
  for (const field of fields) {
    if (field === 'handoutOrder') {
      writeHandoutOrder(print, values.handoutOrder);
      continue;
    }
    if (!isPrintField(field)) throw new TypeError('Unknown PPTX print property: ' + field);
    const name = PPTX_PRINT_ATTRIBUTES[field];
    const value = values[field];
    const token = typeof value === 'boolean' ? (value ? '1' : '0') : value;
    setOoxmlAttribute(print, ooxmlName('', name, ''), token);
  }
  part.write();
}
