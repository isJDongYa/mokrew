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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { bookmarkOffsetsInParagraph } from './word.part03.js';

type Boundary = {paragraphId:string;offset:number};
export type PermissionRange = { id:string;group?:string;editor?:string; colFirst?:number;colLast?:number;
  start: Boundary; end?: Boundary; duplicate?:boolean };
export function registerWordPermissionRanges(paragraph: OoxmlXmlElement, paragraphId: string, ranges: Map<string, PermissionRange>) {
  const text = (node: OoxmlXmlElement, name: string) => getOoxmlAttribute(node, node.name.namespaceUri, name);
  const number = (node: OoxmlXmlElement, name: string) => {
    const value = text(node, name);
    return /^\d+$/u.test(value ?? '') ? Number(value) : undefined;
  };
  for (const [marker, offset] of bookmarkOffsetsInParagraph(paragraph, ['permStart', 'permEnd'])) {
    const id = text(marker, 'id');
    if (!id) continue;
    const known = ranges.get(id);
    if (marker.name.localName === 'permStart') {
      if (known) known.duplicate = true;
      else ranges.set(id, { id, ...optionalField('group', text(marker, 'edGrp')), ...optionalField('editor', text(marker, 'ed')),
        ...optionalField('colFirst', number(marker, 'colFirst')), ...optionalField('colLast', number(marker, 'colLast')), start: { paragraphId, offset } });
    } else if (known) {
      if (known.end) known.duplicate = true;
      else known.end = { paragraphId, offset };
    }
  }
}
