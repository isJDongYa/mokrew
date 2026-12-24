import type { PresentationSlide } from '../presentationTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { findParent, insertBeforeNamedChildren, requiredSlide, root } from '../presentation/editorXmlSupport.js';
import { writeParagraphClicks } from '../compatibility/paragraphTiming.js';
import { inspectPptxPackage } from '../presentation/package.js';

const mc = OOXML_NAMESPACE.markupCompatibility;
const p14 = OOXML_NAMESPACE.powerpoint2010;
const bookmarkPrefix = 'mkPptxBookmark';

// MS-PPTX §2.2.2 places the alternative at slide level, not inside tgtEl.
// Base consumers cannot seek to a bookmark. They can start the same effect
// by clicking its media shape. Preserve every effect, delay and time-node ID.
function timingCarrier(timing: OoxmlXmlElement) {
  if (!timing || !findOoxmlElements(timing, p14, 'bmkTgt').length) return timing;
  const base = cloneOoxmlNode(timing);
  const pml = base.name.namespaceUri;
  for (const condition of findOoxmlElements(base, pml, 'cond')) {
    const target = firstOoxmlElement(condition, pml, 'tgtEl');
    if (!target) continue;
    const bookmark = firstOoxmlElement(target, p14, 'bmkTgt');
    if (!bookmark) continue;
    const spid = getOoxmlAttribute(bookmark, '', 'spid');
    target.children.splice(target.children.indexOf(bookmark), 1, ooxmlElement(ooxmlName(target.name.prefix, 'spTgt', pml), [
      { name: ooxmlName('', 'spid', ''), value: spid! },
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

// Only regenerate the fallback when the entire carrier still matches the one
// we derive from the AST. Keep independent choices authored by other editors.
function generatedTimingCarrier(root: OoxmlXmlElement, parent: OoxmlXmlElement, previous: OoxmlXmlElement) {
  if (parent.name.namespaceUri !== mc || parent.name.localName !== 'Choice'
    || getOoxmlAttribute(parent, '', 'Requires') !== bookmarkPrefix) return;
  const carrier = findParent(root, parent);
  if (carrier && serializeOoxmlXml({ children: [carrier] } as OoxmlXmlDocument) === serializeOoxmlXml({ children: [timingCarrier(previous)] } as OoxmlXmlDocument)) {
    return carrier;
  }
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
