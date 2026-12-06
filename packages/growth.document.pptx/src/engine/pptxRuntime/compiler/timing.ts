// @ts-nocheck
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, firstOoxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { findParent, insertBeforeNamedChildren, requiredSlide, root } from '../presentation/editorXmlSupport.js';
import { inspectPptxPackage } from '../presentation/package.js';

/** Replace the timing subtree of the current native slide with the edited AST. */
export function writePptxTiming(entries, slide) {
  const inspection = inspectPptxPackage(entries);
  const { partPath } = requiredSlide(inspection, slide.id);
  const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const target = root(document);
  let previous = firstOoxmlElement(target, target.name.namespaceUri, 'timing');
  if (!previous) {
    const effectiveSources = new WeakMap();
    const projected = root(processMarkupCompatibility(document, SUPPORTED_PPTX_NAMESPACES, {
      onElement(source, effective) {
        if (effective.name.localName === 'timing' && effective.name.namespaceUri === target.name.namespaceUri) {
          effectiveSources.set(effective, source);
        }
      },
    }));
    previous = effectiveSources.get(firstOoxmlElement(projected, projected.name.namespaceUri, 'timing'));
  }
  const timing = slide.timing && cloneOoxmlNode(slide.timing);
  if (previous) {
    const parent = findParent(target, previous);
    parent.children.splice(parent.children.indexOf(previous), 1, ...(timing ? [timing] : []));
  } else if (timing) {
    if (timing.name.prefix !== target.name.prefix) {
      setOoxmlAttribute(timing, ooxmlName('xmlns', timing.name.prefix, OOXML_NAMESPACE.xmlns), target.name.namespaceUri);
    }
    insertBeforeNamedChildren(target, timing, ['extLst']);
  } else {
    return;
  }
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
}
