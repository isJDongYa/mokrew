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
import type { PresentationSlide } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, firstOoxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { findParent, insertBeforeNamedChildren, requiredSlide, root } from '../presentation/editorXmlSupport.js';
import { writeParagraphClicks } from '../compatibility/paragraphTiming.js';
import { inspectPptxPackage } from '../presentation/package.js';

import { timingCarrier, isGeneratedTimingCarrier } from '../ast/timingCarrier.js';

function generatedTimingCarrier(root: OoxmlXmlElement, parent: OoxmlXmlElement, previous: OoxmlXmlElement) {
  if (parent.name.namespaceUri !== OOXML_NAMESPACE.markupCompatibility || parent.name.localName !== 'Choice') return;
  const carrier = findParent(root, parent);
  if (carrier && isGeneratedTimingCarrier(carrier, parent, previous)) return carrier;
}

/** Replace the timing subtree of the current native slide with the edited AST. */
export function writePptxTiming(entries: Map<string, Uint8Array>, slide: PresentationSlide) {
  const inspection = inspectPptxPackage(entries);
  const { partPath } = requiredSlide(inspection, slide.id);
  const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const target = root(document);
  let previous = firstOoxmlElement(target, target.name.namespaceUri, 'timing');
  if (!previous) {
    const effectiveSources = new WeakMap<OoxmlXmlElement, OoxmlXmlElement>();
    const projected = root(processMarkupCompatibility(document, SUPPORTED_PPTX_NAMESPACES, {
      onElement(source, effective: OoxmlXmlElement) {
        if (effective.name.localName === 'timing' && effective.name.namespaceUri === target.name.namespaceUri) {
          effectiveSources.set(effective, source);
        }
      },
    }));
    const timing = firstOoxmlElement(projected, projected.name.namespaceUri, 'timing');
    previous = timing && effectiveSources.get(timing);
  }
  const timing = slide.timing && cloneOoxmlNode(slide.timing);
  if (timing) writeParagraphClicks(timing, slide.elements as Parameters<typeof writeParagraphClicks>[1], new Set(slide.paragraphClickIds));
  if (previous) {
    const parent = findParent(target, previous);
    if (!parent) throw new Error('Missing PPTX XML parent');
    const generated = generatedTimingCarrier(target, parent, previous);
    const owner = generated ? findParent(target, generated) : parent;
    if (!owner) throw new Error('Missing PPTX XML parent');
    const replacement = timing && (generated || parent === target) ? timingCarrier(timing) : timing;
    owner.children.splice(owner.children.indexOf(generated ?? previous), 1, ...(replacement ? [replacement] : []));
  } else if (timing) {
    if (timing.name.prefix !== target.name.prefix) {
      setOoxmlAttribute(timing, ooxmlName('xmlns', timing.name.prefix, OOXML_NAMESPACE.xmlns), target.name.namespaceUri);
    }
    insertBeforeNamedChildren(target, timingCarrier(timing), ['extLst']);
  } else {
    return;
  }
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
}
