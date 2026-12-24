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
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Element = { name: { namespaceUri: string; localName: string } };
const extensionUri = '{D42A27DB-BD31-4B8C-83A1-F6EECF244321}';
const nonVisual = new Set(['nvSpPr', 'nvGrpSpPr', 'nvPicPr', 'nvCxnSpPr', 'nvGraphicFramePr', 'nvContentPartPr']);

// MS-PPTX §2.2.9. Search only the drawing's own nvPr. Never consume
// a nested drawing's marker, a cNvPr creationId or a vendor namesake.
type Source = (properties: import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement) => Element;
export function drawingModificationMarker(node: Element, source?: Source) {
  const ns = node.name.namespaceUri;
  if (ns !== OOXML_NAMESPACE.presentationml && ns !== OOXML_NAMESPACE.strictPresentationml) return;
  const extensions = childOoxmlElements(node, ns, undefined)
    .filter((child: Element) => nonVisual.has(child.name.localName))
    .flatMap((parent: Element) => childOoxmlElements(parent, ns, 'nvPr'))
    .flatMap(properties => childOoxmlElements(source?.(properties) ?? properties, ns, 'extLst'))
    .flatMap((list: Element) => childOoxmlElements(list, ns, 'ext'))
    .filter((ext: Element) => getOoxmlAttribute(ext, '', 'uri')?.toUpperCase() === extensionUri);
  if (extensions.length !== 1) return;
  const markers = childOoxmlElements(itemAt(extensions, 0), OOXML_NAMESPACE.powerpoint2010, 'modId');
  if (markers.length !== 1 || !markers[0]) return;
  const raw = getOoxmlAttribute(markers[0], '', 'val')?.trim();
  if (raw && /^(?:\+?\d+|-0+)$/u.test(raw) && Number(raw) <= 0xffffffff) {
    return { node: markers[0], value: Math.abs(Number(raw)) };
  }
  return undefined;
}

export function readPptxDrawingModificationId(node: Element, source?: Source): number | undefined {
  return drawingModificationMarker(node, source)?.value;
}

export function writePptxDrawingModificationId(node: Element, value: number) {
  const target = drawingModificationMarker(node);
  if (!target) throw new Error('PPTX drawing modification marker is missing or ambiguous');
  setOoxmlAttribute(target.node, ooxmlName('', 'val', ''), String(value));
}
