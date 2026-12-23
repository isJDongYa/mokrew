import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { parseOoxmlXml, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { allocatePptxPresentationPropertiesPath } from '../ast/printProperties.js';
import { allocateRelationshipId, relativeTarget, root } from './editorXmlSupport.js';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';

export function openPptxPresentationPropertiesPart(entries: Map<string, Uint8Array>, inspection = inspectPptxPackage(entries)) {
  const presentationPart = inspection.parts.presentation;
  const authored = inspection.parts.presentationProperties;
  const profile = inspection.profile;
  const partPath = authored?.partPath ?? allocatePptxPresentationPropertiesPath(presentationPart, entries.keys());
  const document = authored
    ? parseOoxmlXml(readArchiveText(entries, partPath), partPath)
    : parseOoxmlXml('<p:presentationPr xmlns:p="' + profile.presentationml + '"/>', partPath);
  return {
    partPath, settings: root(document), profile,
    write() {
      writeArchiveText(entries, partPath, serializeOoxmlXml(document));
      if (authored) return;
      updateOoxmlContentTypes(entries, {
        overrides: { [partPath]: 'application/vnd.openxmlformats-officedocument.presentationml.presProps+xml' },
      });
      const relationships = pptxRelationshipsFor(inspection.packageModel, presentationPart);
      updateOoxmlRelationships(entries, presentationPart, { upsert: [{
        id: allocateRelationshipId(relationships), type: profile.documentRelationships + '/presProps',
        target: relativeTarget(presentationPart, partPath), targetMode: 'Internal',
      }] });
    },
  };
}
