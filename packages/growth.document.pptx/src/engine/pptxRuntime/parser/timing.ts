import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { describePptxTimingRoots } from '../ast/timingStructure.js';

/** Read an archive part independently of the session for package inspection. */
export function readPptxTimingAst(entries: ReadonlyMap<string, Uint8Array>, partPath: string) {
  const xml = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const view = processMarkupCompatibility(xml, SUPPORTED_PPTX_NAMESPACES);
  const slide = childOoxmlElements(view, undefined, 'sld')[0];
  if (!slide) throw new Error('The PPTX timing part has no slide root: ' + partPath);
  return describePptxTimingRoots(slide.name, slide.children, partPath);
}
