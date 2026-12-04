import { ooxmlContentTypeForPart, parseOoxmlPackageModel, resolveOoxmlOfficeDocumentPart } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { readWordAuxiliary } from './wordAuxiliary.js';
import type { DocxArchiveReader, DocxXmlPart } from './ast/xmlPart.js';

const officeRelationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const strictOfficeRelationship = 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument';
const identities = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml': 'document',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml': 'template',
  'application/vnd.ms-word.document.macroEnabled.main+xml': 'macroDocument',
  'application/vnd.ms-word.template.macroEnabledTemplate.main+xml': 'macroTemplate',
} as const;

export function readWordPackage(entries: DocxArchiveReader, readXmlPart?: (path: string) => DocxXmlPart) {
  const model = parseOoxmlPackageModel(entries, {
    allowEquivalentDefaults: true,
    readXmlPart: readXmlPart && ((path: string) => readXmlPart(path).tree),
  });
  const documentPart: string = resolveOoxmlOfficeDocumentPart(entries, {
    label: 'DOCX', relationshipTypes: [officeRelationship, strictOfficeRelationship], contentTypes: Object.keys(identities),
  }, model);
  const contentType = ooxmlContentTypeForPart(model.contentTypes, documentPart) as keyof typeof identities;
  const parts = [...entries.keys()].map(path => ({ path, contentType: ooxmlContentTypeForPart(model.contentTypes, path) as string | undefined }));
  const missingTargets: Array<{ part: string; id: string; target: string }> = [];
  const invalidExternalUris: Array<{ part: string; id: string; target: string }> = [];
  for (const { relationshipPart, relationships } of model.relationshipSets) {
    for (const relationship of relationships) {
      if (relationship.targetMode !== 'Internal') {
        if (relationship.diagnostic === 'invalid-external-uri') invalidExternalUris.push({ part: relationshipPart, id: relationship.id, target: relationship.target });
        continue;
      }
      const target: string = relationship.resolvedTarget.split(/[?#]/u, 1)[0];
      if (!entries.has(target)) missingTargets.push({ part: relationshipPart, id: relationship.id, target: relationship.target });
    }
  }
  return { documentPart, identity: identities[contentType], contentType, parts, missingTargets, invalidExternalUris,
    signatureInspection: inspectOoxmlDigitalSignatures(entries, model),
    auxiliary: readWordAuxiliary(entries, documentPart, model, readXmlPart?.(documentPart)), ...model };
}
