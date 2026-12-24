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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Element = { name: { namespaceUri: string } };

// MS-PPTX §2.2.9. Other creationId elements (notably a16 on shapes)
// have different ownership, value types and rules when cloning a slide.
function slideIdentity(common: Element | undefined) {
  if (!common) return;
  const ns = common.name.namespaceUri;
  for (const list of childOoxmlElements(common, ns, 'extLst')) {
    for (const ext of childOoxmlElements(list, ns, 'ext')) {
      if (getOoxmlAttribute(ext, '', 'uri')?.toUpperCase() !== '{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}') continue;
      const [id] = childOoxmlElements(ext, OOXML_NAMESPACE.powerpoint2010, 'creationId');
      if (id) return id;
    }
  }
  return undefined;
}

export function readPptxSlideCreationId(common: Element | undefined): number | undefined {
  const val = getOoxmlAttribute(slideIdentity(common), '', 'val')?.trim();
  if (val && /^\+?\d+$/u.test(val) && Number(val) <= 0xffff_ffff) return Number(val);
  return undefined;
}

export function writePptxSlideCreationId(common: Element, id: number): void {
  const target = slideIdentity(common);
  if (!target) throw new Error('PPTX duplicate slide has no registered creationId extension');
  setOoxmlAttribute(target, ooxmlName('', 'val', ''), String(id));
}
