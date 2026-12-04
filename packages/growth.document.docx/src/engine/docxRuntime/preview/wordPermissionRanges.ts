// @ts-nocheck
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { bookmarkOffsetsInParagraph } from './word.part03.js';

export function registerWordPermissionRanges(paragraph, paragraphId, ranges) {
  const text = (node, name) => getOoxmlAttribute(node, node.name.namespaceUri, name);
  const number = (node, name) => {
    const value = text(node, name);
    return /^\d+$/u.test(value ?? '') ? Number(value) : undefined;
  };
  for (const [marker, offset] of bookmarkOffsetsInParagraph(paragraph, ['permStart', 'permEnd'])) {
    const id = text(marker, 'id');
    if (!id) continue;
    const known = ranges.get(id);
    if (marker.name.localName === 'permStart') {
      if (known) known.duplicate = true;
      else ranges.set(id, { id, group: text(marker, 'edGrp'), editor: text(marker, 'ed'),
        colFirst: number(marker, 'colFirst'), colLast: number(marker, 'colLast'), start: { paragraphId, offset } });
    } else if (known) {
      if (known.end) known.duplicate = true;
      else known.end = { paragraphId, offset };
    }
  }
}
