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
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { OOXML_NAMESPACE as namespace } from '@mokrew/document/opc/ooxml/namespaces';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { getOoxmlAttribute, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { namespaceUri: string; localName: string };
type XmlNode = { kind: 'element'; name: Name; children: XmlNode[] } | { kind: string };

export function copiedPptxCommentId(id: string, slideId: string): string {
  const digest = sha256Hex('pptx:copied-comment:' + slideId + ':' + id.toUpperCase()).toUpperCase();
  const variant = ((parseInt(digest.charAt(16), 16) & 3) | 8).toString(16).toUpperCase();
  return '{' + digest.slice(0, 8) + '-' + digest.slice(8, 12) + '-8' + digest.slice(13, 16)
    + '-' + variant + digest.slice(17, 20) + '-' + digest.slice(20, 32) + '}';
}

export function copyPptxModernCommentPart(entries: Map<string, Uint8Array>, original: string, target: string,
  originalSlideId: string, copySlideId: string, creationId?: number): void {
  const document = parseOoxmlXml(readArchiveText(entries, original), original) as { children: XmlNode[] };
  rebindPptxModernCommentPart(document, originalSlideId, copySlideId, creationId);
  writeArchiveText(entries, target, serializeOoxmlXml(document as Parameters<typeof serializeOoxmlXml>[0]));
}

export function rebindPptxModernCommentPart(document: { children: XmlNode[] }, originalSlideId: string, copySlideId: string, creationId?: number): void {
  const attribute = (name: string) => ooxmlName('', name, '');
  const visit = (nodes: XmlNode[]) => {
    for (const raw of nodes) {
      if (raw.kind !== 'element') continue;
      const node = raw as Extract<XmlNode, { kind: 'element' }>;
      const { namespaceUri, localName } = node.name;
      if (namespaceUri === namespace.powerpoint2013Command && localName === 'sldMk'
        && getOoxmlAttribute(node, '', 'sldId') === originalSlideId) {
        setOoxmlAttribute(node, attribute('sldId'), copySlideId);
        if (creationId !== undefined && getOoxmlAttribute(node, '', 'cId') !== undefined) {
          setOoxmlAttribute(node, attribute('cId'), String(creationId));
        }
      }
      if (namespaceUri === namespace.powerpoint2018Comments && (localName === 'cm' || localName === 'reply')) {
        const id = getOoxmlAttribute(node, '', 'id');
        if (id) setOoxmlAttribute(node, attribute('id'), copiedPptxCommentId(id, copySlideId));
      }
      visit(node.children);
    }
  };
  visit(document.children);
}
