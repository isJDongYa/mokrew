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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import {
  childOoxmlElements, firstOoxmlElement, getOoxmlAttribute,
  ooxmlElement, ooxmlName, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxNativeId, pptxIdentityExtension as EXTENSION_URI, pptxIdentityNamespace as IDENTITY_NAMESPACE } from '../ast/nodeIdentity.js';


function extensionSlot(root: OoxmlXmlElement) {
  const namespace = root.name.namespaceUri;
  const list: OoxmlXmlElement | undefined = firstOoxmlElement(root, namespace, 'extLst');
  const extension = list && (childOoxmlElements(list, namespace, 'ext'))
    .find(item => getOoxmlAttribute(item, '', 'uri') === EXTENSION_URI);
  return { namespace, list, extension };
}

export function readPptxRetiredIds(root: OoxmlXmlElement, minimum: number, maximum: number): readonly string[] {
  const { extension } = extensionSlot(root);
  const identity = extension && firstOoxmlElement(extension, IDENTITY_NAMESPACE, 'retired');
  const stored: string = getOoxmlAttribute(identity, '', 'ids') ?? '';
  const ids = stored.split(/\s+/u).map((value: string) => pptxNativeId(value, minimum, maximum));
  return Object.freeze([...new Set(ids.filter(value => value !== undefined).map(String))]);
}

export function writePptxRetiredIds(root: OoxmlXmlElement, ids: readonly string[]): boolean {
  const { namespace, list, extension } = extensionSlot(root);
  const identity = extension && firstOoxmlElement(extension, IDENTITY_NAMESPACE, 'retired');
  const value = ids.join(' ');
  if (identity && getOoxmlAttribute(identity, '', 'ids') === value || !identity && !ids.length) return false;
  if (list && extension && identity && !ids.length) {
    extension.children.splice(extension.children.indexOf(identity), 1);
    if (!childOoxmlElements(extension, undefined, undefined).length) list.children.splice(list.children.indexOf(extension), 1);
    if (!childOoxmlElements(list, undefined, undefined).length) root.children.splice(root.children.indexOf(list), 1);
    return true;
  }
  const targetList = list ?? ooxmlElement(ooxmlName(root.name.prefix, 'extLst', namespace));
  if (!list) root.children.push(targetList);
  const targetExtension = extension ?? ooxmlElement(ooxmlName(root.name.prefix, 'ext', namespace), [
    { name: ooxmlName('', 'uri', ''), value: EXTENSION_URI },
  ]);
  if (!extension) targetList.children.push(targetExtension);
  const target = identity ?? ooxmlElement(ooxmlName('mkIdentity', 'retired', IDENTITY_NAMESPACE), [
    { name: ooxmlName('xmlns', 'mkIdentity', OOXML_NAMESPACE.xmlns), value: IDENTITY_NAMESPACE },
  ]);
  if (!identity) targetExtension.children.push(target);
  setOoxmlAttribute(target, ooxmlName('', 'ids', ''), value);
  return true;
}
