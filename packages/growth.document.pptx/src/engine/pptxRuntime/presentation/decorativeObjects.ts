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
import { optionalField } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

export const decorativeExtensionUri = '{C183D7F6-B498-43B3-948B-1728B52AA6E4}';
type Name = ReturnType<typeof ooxmlName>;
type Element = { name: Name; children: { kind: string }[]; kind: string };

function decorativeNodes(identity: Element | undefined, drawing: string): { list?: Element; extension?: Element; marker?: Element } {
  const list = identity && childOoxmlElements(identity, drawing, 'extLst')[0];
  const extension = list && childOoxmlElements(list, drawing, 'ext').find(
    (node: Element) => getOoxmlAttribute(node, '', 'uri')?.toUpperCase() === decorativeExtensionUri);
  const marker = extension && childOoxmlElements(extension, OOXML_NAMESPACE.drawingDecorative, 'decorative')[0];
  return { ...optionalField('list', list), ...optionalField('extension', extension), ...optionalField('marker', marker) };
}

export function readPptxDecorativeObject(identity: Element | undefined, drawing: string): boolean | undefined {
  const { marker } = decorativeNodes(identity, drawing);
  const raw = getOoxmlAttribute(marker ?? identity, '', marker ? 'val' : 'decorative')?.trim();
  if (raw === '0' || raw === 'false') return false;
  if (raw === '1' || raw === 'true') return true;
  return undefined;
}

export function writePptxDecorativeObject(identity: Element, drawing: string, decorative: boolean): void {
  let { list, extension, marker } = decorativeNodes(identity, drawing);
  if (!list) {
    list = ooxmlElement(ooxmlName('a', 'extLst', drawing));
    setOoxmlAttribute(list, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), drawing);
    identity.children.push(list);
  }
  if (!extension) {
    extension = ooxmlElement(ooxmlName(list.name.prefix, 'ext', drawing));
    setOoxmlAttribute(extension, ooxmlName('', 'uri', ''), decorativeExtensionUri);
    list.children.push(extension);
  }
  if (!marker) {
    marker = ooxmlElement(ooxmlName('adec', 'decorative', OOXML_NAMESPACE.drawingDecorative));
    setOoxmlAttribute(marker, ooxmlName('xmlns', 'adec', OOXML_NAMESPACE.xmlns), OOXML_NAMESPACE.drawingDecorative);
    extension.children.push(marker);
  }
  setOoxmlAttribute(marker, ooxmlName('', 'val', ''), decorative ? '1' : '0');
}
