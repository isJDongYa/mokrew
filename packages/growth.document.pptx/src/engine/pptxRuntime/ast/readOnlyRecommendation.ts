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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

// MS-PPTX 2.2.16. A recommendation is independent of modifyVerifier.
export const recommendedUri = '{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}';
export const recommendedNamespace = 'http://schemas.microsoft.com/office/powerpoint/2017/10/main';

// Parsing, writing and extension retention must agree on the exact node.
// The same local name may occur in other extensions or their private data.
export function readOnlyRecommendation(settings: OoxmlXmlElement | undefined, p: string) {
  const lists = settings?.name.namespaceUri === p && settings.name.localName === 'presentationPr'
    ? childOoxmlElements(settings, p, 'extLst') : [];
  const slots = lists.flatMap(list => childOoxmlElements(list, p, 'ext'))
    .filter(ext => getOoxmlAttribute(ext, '', 'uri')?.toUpperCase() === recommendedUri);
  const values = slots.flatMap(slot => childOoxmlElements(slot, recommendedNamespace, 'readonlyRecommended'));
  return { slot: slots[0], node: values[0], conflict: lists.length > 1 || slots.length > 1 || values.length > 1 };
}
