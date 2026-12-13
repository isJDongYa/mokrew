// @ts-nocheck
import { officePackageFromArchive } from '@mokrew/document/opc/opc/package';
import { getMimeTypeByPartPath, normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { extname } from 'node:path';
import { parseWordContent } from './word.js';
import { isWordSvgResource } from '../wordVectorIcon.js';
import { docxStandardProfile } from '../ast/packageView.js';

export function parseDocxWordContent(entries, filePath, container, readXmlPart) {
  const resources = {};
  const addResource = partPath => {
    const path = normalizePartPath(partPath);
    if (!path) return '';
    resources[path] ??= { id: path, path, mimeType: getMimeTypeByPartPath(path), url: '' };
    return path;
  };
  const { documentPart, identity, contentType, contentTypes, parts, missingTargets, invalidExternalUris, properties,
    specialParts, signatureInspection, auxiliary } = container;
  const relationshipsBySource = new Map(container.relationshipSets.map(({ sourcePart, relationships }) => [sourcePart, relationships]));
  const office = officePackageFromArchive(entries);
  const isSvgPart = path => isWordSvgResource(entries.get(office.resolvePartPath(path)));
  const word = parseWordContent({ ...office, isSvgPart, readXmlPart, relationshipsBySource }, addResource, documentPart);
  const standard = docxStandardProfile(word.documentFamily);
  const expectedExtension = { document: '.docx', macroDocument: '.docm', template: '.dotx', macroTemplate: '.dotm' }[identity];
  return {
    word,
    standard,
    resources,
    wordPackage: {
      documentPart, identity, contentType, partCount: parts.length, expectedExtension,
      extensionMismatch: extname(filePath).toLowerCase() !== expectedExtension,
      schemaFamily: word.documentFamily, standard, missingTargets, invalidExternalUris,
      contentTypeDiagnostics: contentTypes.diagnostics ?? [], properties,
      thumbnails: specialParts.thumbnails, signatures: signatureInspection.signatures,
      signatureOrigins: signatureInspection.origins, macros: specialParts.macros,
      embeddedObjects: specialParts.embeddedObjects, auxiliary,
    },
  };
}
