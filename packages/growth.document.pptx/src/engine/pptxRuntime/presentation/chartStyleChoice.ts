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
import type { OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE as ns, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxAlternateChartStyle } from '../ast/chartAppearance.js';

const chart2010 = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
// Recognize c14 for this style carrier only. Other c14 constructs have
// independent support requirements and must still reach their fallbacks.
const supported = new Set<string>([...SUPPORTED_PPTX_NAMESPACES, chart2010]);
type Xml = { name: { namespaceUri: string; localName: string } };
type Selection = { selected: number | 'fallback' | null; choices: { requires: { namespace?: string }[] }[] };
type Choice = { alternateStyle: PptxAlternateChartStyle; style?: number; pair?: { primary: Xml; fallback: Xml } };
const elements = (node: Xml): Xml[] => childOoxmlElements(node, undefined, undefined);
const named = (node: Xml, uri: string, name: string) => node.name.namespaceUri === uri && node.name.localName === name;

function numberOf(node: Xml | undefined) {
  const raw = node && getOoxmlAttribute(node, '', 'val')?.trim();
  return raw && /^\+?\d+$/u.test(raw) && Number.isSafeInteger(Number(raw)) ? Number(raw) : undefined;
}

export function pptxChartStyleChoice(root: Xml): Choice | undefined {
  const children = elements(root);
  const carriers = children.filter(node => named(node, ns.markupCompatibility, 'AlternateContent') &&
    elements(node).some(branch => elements(branch).some(element => element.name.localName === 'style')));
  if (!carriers.length) return undefined;
  const ambiguous: Choice = { alternateStyle: Object.freeze({ source: 'unresolved', issue: 'ambiguous-structure' }) };
  if (carriers.length !== 1 || children.some(node => node.name.localName === 'style')) return ambiguous;
  const carrier = itemAt(carriers, 0);
  const selections: Selection[] = [];
  try {
    processMarkupCompatibility({ children: [{ ...root, children: [carrier as OoxmlXmlNode] } as OoxmlXmlNode] } as import('@mokrew/document/opc/ooxml/index').OoxmlXmlDocument, supported, {
      validateOrder: true, onAlternate: (choice: Selection, element: Xml) => {
        if (element === carrier) selections.push(choice);
      },
    });
  } catch {
    return ambiguous;
  }
  const selection = selections[0];
  if (!selection) return ambiguous;
  const choices = elements(carrier).filter(node => named(node, ns.markupCompatibility, 'Choice'));
  const fallbackBranch = elements(carrier).find(node => named(node, ns.markupCompatibility, 'Fallback'));
  const one = (branch: Xml | undefined, namespace: string) => {
    const nodes = branch ? elements(branch) : [];
    return nodes.length === 1 && named(itemAt(nodes, 0), namespace, 'style') ? nodes[0] : undefined;
  };
  const fallback = one(fallbackBranch, root.name.namespaceUri);
  const legacy = numberOf(fallback);
  const validFallback = legacy !== undefined && legacy >= 1 && legacy <= 48;
  const index = selection.selected;
  const primary = typeof index === 'number' && selection.choices[index]?.requires.some(item => item.namespace === chart2010)
    ? one(choices[index], chart2010) : undefined;
  const modern = numberOf(primary);
  const validExtension = modern !== undefined && modern >= 101 && modern <= 148;
  const alternateStyle = Object.freeze({
    source: validExtension ? 'office-2010' : validFallback ? 'fallback' : 'unresolved',
    ...(modern !== undefined ? { primary: modern } : {}),
    ...(legacy !== undefined ? { fallback: legacy } : {}),
    ...(!validExtension ? { issue: primary ? 'invalid-extension' : 'unsupported-choice' }
      : !validFallback ? { issue: 'invalid-fallback' } : legacy !== modern - 100 ? { issue: 'fallback-disagrees' } : {}),
  } as const);
  // Retain a malformed or unrecognized alternative verbatim. A divergent
  // pair with both values valid can be repaired by an explicit style edit.
  return { alternateStyle, style: validExtension ? modern - 100 : validFallback ? legacy : undefined,
    ...(primary && fallback && validExtension && validFallback ? { pair: { primary, fallback } } : {}) };
}
