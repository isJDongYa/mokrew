import { ooxmlContentTypeForPart, parseOoxmlPackageModel, resolveOoxmlOfficeDocumentPart } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readWordAuxiliary } from './wordAuxiliary.js';
import { docxXmlPartLocations, type DocxArchiveReader, type DocxXmlPart } from '../ast/xmlPart.js';
import { findMissingDocxTargets, type MissingDocxTarget } from '../opc/missingTargets.js';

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
  const missingTargets = locateMissingTargets(findMissingDocxTargets(entries, model.relationshipSets), readXmlPart);
  const invalidExternalUris: Array<{ part: string; id: string; target: string }> = [];
  for (const { relationshipPart, relationships } of model.relationshipSets) {
    for (const relationship of relationships) {
      if (relationship.diagnostic === 'invalid-external-uri') {
        invalidExternalUris.push({ part: relationshipPart, id: relationship.id, target: relationship.target });
      }
    }
  }
  return { documentPart, identity: identities[contentType], contentType, parts, missingTargets, invalidExternalUris,
    signatureInspection: inspectOoxmlDigitalSignatures(entries, model),
    auxiliary: readWordAuxiliary(entries, documentPart, model, readXmlPart?.(documentPart), readXmlPart), ...model };
}

function locateMissingTargets(targets: readonly MissingDocxTarget[], readXmlPart?: (path: string) => DocxXmlPart) {
  if (!readXmlPart) return targets;
  const namespace = OOXML_NAMESPACE.relationships;
  const byPart = new Map<string, Map<string, { start: number; end: number }>>();
  return targets.map(target => {
    let spans = byPart.get(target.part);
    if (!spans) {
      spans = new Map();
      byPart.set(target.part, spans);
      const part = readXmlPart(target.part);
      const locations = docxXmlPartLocations(part);
      const root = childOoxmlElements(part.tree, namespace, 'Relationships')[0];
      if (locations && root) for (const node of childOoxmlElements(root, namespace, 'Relationship')) {
        const id = getOoxmlAttribute(node, '', 'Id');
        const span = locations.get(node);
        if (id && span) spans.set(id, span);
      }
    }
    const sourceSpan = spans.get(target.id);
    return sourceSpan ? { ...target, sourceSpan } : target;
  });
}
