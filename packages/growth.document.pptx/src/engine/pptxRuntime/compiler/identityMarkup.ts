import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxRetiredIdentities } from '../ast/nodeIdentity.js';
import { writePptxRetiredIds } from '../presentation/identityMarkup.js';
import { inspectPptxPackage, parsePptxPart, pptxDocumentRoot } from '../presentation/package.js';

export function materializePptxRetiredIdentities(entries: Map<string, Uint8Array>, identities: PptxRetiredIdentities) {
  if (!identities.slides.length && !Object.keys(identities.shapes).length) return;
  const inspection = inspectPptxPackage(entries);
  const encode = (partPath: string, name: string, ids: readonly string[]) => {
    const document = parsePptxPart(entries, partPath);
    if (writePptxRetiredIds(pptxDocumentRoot(document, name, partPath), ids)) {
      writeArchiveText(entries, partPath, serializeOoxmlXml(document));
    }
  };
  if (identities.slides.length) encode(inspection.parts.presentation, 'presentation', identities.slides);
  for (const { id, partPath } of inspection.parts.slides) {
    const retired = identities.shapes[id];
    if (retired?.length) encode(partPath, 'sld', retired);
  }
}
