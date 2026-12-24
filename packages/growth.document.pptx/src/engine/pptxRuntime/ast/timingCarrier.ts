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
import { cloneOoxmlNode, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

const mc = OOXML_NAMESPACE.markupCompatibility;
const p14 = OOXML_NAMESPACE.powerpoint2010;
const bookmarkPrefix = 'mkPptxBookmark';

// MS-PPTX §2.2.2 places the alternative at slide level, not inside tgtEl.
// Base consumers cannot seek to a bookmark. They can start the same effect
// by clicking its media shape. Preserve every effect, delay and time-node ID.
export function timingCarrier(timing: OoxmlXmlElement) {
  if (!timing || !findOoxmlElements(timing, p14, 'bmkTgt').length) return timing;
  const base = cloneOoxmlNode(timing);
  const pml = base.name.namespaceUri;
  for (const condition of findOoxmlElements(base, pml, 'cond')) {
    const target = firstOoxmlElement(condition, pml, 'tgtEl');
    if (!target) continue;
    const bookmark = firstOoxmlElement(target, p14, 'bmkTgt');
    if (!bookmark) continue;
    const spid = getOoxmlAttribute(bookmark, '', 'spid');
    if (!spid) throw new Error('Missing PPTX bookmark shape ID');
    target.children.splice(target.children.indexOf(bookmark), 1, ooxmlElement(ooxmlName(target.name.prefix, 'spTgt', pml), [
      { name: ooxmlName('', 'spid', ''), value: spid },
    ]));
    setOoxmlAttribute(condition, ooxmlName('', 'evt', ''), 'onClick');
  }
  return ooxmlElement(ooxmlName('mc', 'AlternateContent', mc), [
    { name: ooxmlName('xmlns', 'mc', OOXML_NAMESPACE.xmlns), value: mc },
    { name: ooxmlName('xmlns', bookmarkPrefix, OOXML_NAMESPACE.xmlns), value: p14 },
  ], [
    ooxmlElement(ooxmlName('mc', 'Choice', mc), [
      { name: ooxmlName('', 'Requires', ''), value: bookmarkPrefix },
    ], [timing]),
    ooxmlElement(ooxmlName('mc', 'Fallback', mc), [], [base]),
  ]);
}

// Parser and writer accept only the exact fallback derived from our active
// timing branch. An independently authored alternative must stay opaque.
export function isGeneratedTimingCarrier(carrier: OoxmlXmlElement, choice: OoxmlXmlElement, timing: OoxmlXmlElement) {
  return choice.name.namespaceUri === mc && choice.name.localName === 'Choice'
    && getOoxmlAttribute(choice, '', 'Requires') === bookmarkPrefix
    && serializeOoxmlXml({ kind:'document', children:[carrier] }) ===
      serializeOoxmlXml({ kind:'document', children:[timingCarrier(timing)] });
}
