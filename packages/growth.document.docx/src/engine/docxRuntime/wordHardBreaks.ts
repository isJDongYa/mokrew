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
import { childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';

type OoxmlElement = ReturnType<typeof childOoxmlElements>[number];
type HardBreak = { parent: OoxmlElement; node: OoxmlElement; kind: 'page' | 'column' };

export function wordHardBreaks(paragraph: OoxmlElement, active?: ReadonlySet<OoxmlElement>): HardBreak[] {
  const result: HardBreak[] = [];
  function collect(parent: OoxmlElement): void {
    for (const node of childOoxmlElements(parent, undefined, undefined)) {
      const { namespaceUri, localName } = node.name;
      const word = namespaceUri === OOXML_NAMESPACE.wordprocessingml || namespaceUri === OOXML_NAMESPACE.strictWordprocessingml;
      if (word && active && !active.has(node)) continue;
      if (word && localName === 'p') continue;
      if (word && localName === 'br') {
        const kind = getOoxmlAttribute(node, namespaceUri, 'type');
        if (kind === 'page' || kind === 'column') result.push({ parent, node, kind });
      } else collect(node);
    }
  }
  collect(paragraph);
  return result;
}
