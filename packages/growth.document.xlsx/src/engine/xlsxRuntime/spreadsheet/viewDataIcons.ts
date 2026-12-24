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
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { XmlElement } from './xmlMappedFields.js';
import { XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE as ns } from './metadata.js';

const normal = 'showDataTypeIcons', custom = 'showDataTypeIconsCustomSheetView';
const localName = (view: XmlElement) => view.name.localName === 'customSheetView' ? custom : normal;

// §2.6.261–263 specifies a separate declaration per view. Do not scan
// descendants: opaque vendor data can contain a nested copy of a view.
function locate(view: XmlElement) {
  const main = view.name.namespaceUri;
  const lists: XmlElement[] = childOoxmlElements(view, main, 'extLst');
  if (lists.length > 1) throw new Error('Duplicate XLSX sheet view extLst');
  let declaration: XmlElement | undefined;
  if (lists.length) for (const ext of childOoxmlElements(itemAt(lists, 0), main, 'ext')) {
    for (const node of childOoxmlElements(ext, ns, undefined)) {
      if (node.name.localName !== normal && node.name.localName !== custom) continue;
      if (node.name.localName !== localName(view) || declaration || childOoxmlElements(ext, undefined, undefined).length !== 1
        || node.attributes.some(({name}) => name.namespaceUri !== OOXML_NAMESPACE.xmlns
          && (name.namespaceUri || name.localName !== 'visible'))
        || node.children.some(n => n.kind === 'element' || ((n.kind === 'text' || n.kind === 'cdata') && n.value.trim())))
        throw new Error('Invalid or duplicate XLSX ' + localName(view) + ' extension');
      declaration = node;
    }
  }
  return { list: lists[0], declaration };
}

export function readDataTypeIcons(view: XmlElement): boolean {
  const { declaration } = locate(view);
  const raw = getOoxmlAttribute(declaration, '', 'visible')?.trim();
  if (raw === undefined || raw === '1' || raw === 'true') return true;
  if (raw === '0' || raw === 'false') return false;
  throw new Error('XLSX ' + localName(view) + ' visible must be a boolean');
}

export function setDataTypeIcons(view: XmlElement, visible: boolean) {
  if (typeof visible !== 'boolean') throw new TypeError('XLSX showDataTypeIcons must be a boolean');
  let { list, declaration } = locate(view);
  if (!declaration) {
    const { prefix, namespaceUri } = view.name;
    if (!list) {
      list = ooxmlElement(ooxmlName(prefix, 'extLst', namespaceUri));
      view.children.push(list);
    }
    const ext = ooxmlElement(ooxmlName(prefix, 'ext', namespaceUri));
    setOoxmlAttribute(ext, ooxmlName('', 'uri', ''), ns);
    list.children.push(ext);
    declaration = ooxmlElement(ooxmlName('sdti', localName(view), ns));
    // Scope the prefix locally, even if an ancestor already binds it.
    setOoxmlAttribute(declaration, ooxmlName('xmlns', 'sdti', OOXML_NAMESPACE.xmlns), ns);
    ext.children.push(declaration);
  }
  setOoxmlAttribute(declaration, ooxmlName('', 'visible', ''), visible ? '1' : '0');
}
