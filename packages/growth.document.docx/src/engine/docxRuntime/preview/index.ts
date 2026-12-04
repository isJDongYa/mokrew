// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/preview/index.mjs
import { readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { extname } from 'node:path';
import { createOpcDocumentPreview } from '@mokrew/document/opc/projection/documentPreview';
import { parseWordPreview } from './word.js';
import { readWordPackage } from '../wordPackage.js';

export function parseDocxPreviewBuffer(filePath, buffer, options = {}) {
  return parseDocxPreviewArchive(filePath, readOoxmlArchive(buffer), options);
}

export function parseDocxPreviewArchive(filePath, entries, options = {}) {
  const container = options.container ?? readWordPackage(entries);
  return createOpcDocumentPreview({
    entries,
    filePath,
    format: 'docx',
    officeKind: 'word',
    resourceUrlBuilder: options.resourceUrlBuilder,
    parseContent: ({ package: pkg, addResource }) => {
      const { documentPart, identity, contentType, contentTypes, parts, missingTargets, invalidExternalUris, properties, specialParts, signatureInspection, auxiliary } = container;
      const word = parseWordPreview(pkg, addResource, documentPart, options.mainPart);
      const expectedExtension = { document: '.docx', macroDocument: '.docm', template: '.dotx', macroTemplate: '.dotm' }[identity];
      return { word, wordPackage: { documentPart, identity, contentType, partCount: parts.length,
        expectedExtension, extensionMismatch: extname(filePath).toLowerCase() !== expectedExtension,
        schemaFamily: word.documentFamily, missingTargets, invalidExternalUris, contentTypeDiagnostics: contentTypes.diagnostics ?? [], properties,
        thumbnails: specialParts.thumbnails, signatures: signatureInspection.signatures, signatureOrigins: signatureInspection.origins,
        macros: specialParts.macros, embeddedObjects: specialParts.embeddedObjects, auxiliary } };
    },
  });
}

export { parseWordPreview } from './word.js';
