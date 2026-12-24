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
import type { OoxmlEntrySource, OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import { createHash } from 'node:crypto';
import { officePackageFromArchive } from '@mokrew/document/opc/opc/package';
import { getMimeTypeByPartPath, normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { extname } from 'node:path';
import { bindWordIntrinsicFields } from '../wordIntrinsicFields.js';
import { bindWordPropertyFields } from '../wordPropertyFields.js';
import { parseWordContent } from './word.js';
import { docxStandardProfile } from '../ast/packageView.js';

// Document-scoped face caches must distinguish equal filenames and
// different font programs. Resources are immutable through AST history.
const fontDigests=new WeakMap<Uint8Array,string>();
export function parseDocxWordContent(entries: OoxmlEntrySource, filePath: string, container: ReturnType<typeof import('./wordPackage.js').readWordPackage>,
  readXmlPart: (path:string) => import('../ast/xmlPart.js').DocxXmlPart) {
  const resources: import('../ast/wordPackage.js').DocumentContent['resources'] = {};
  const addResource = (partPath: string) => {
    const path = normalizePartPath(partPath);
    if (!path) return '';
    const type = partTypes.get(path);
    resources[path] ??= { id: path, path, mimeType: type?.startsWith('image/') ? type : getMimeTypeByPartPath(path), url: '' };
    return path;
  };
  const { documentPart, identity, contentType, contentTypes, parts, missingTargets, invalidExternalUris, properties,
    specialParts, signatureInspection, auxiliary } = container;
  const relationshipsBySource = new Map<string, readonly OoxmlPackageRelationship[]>(container.relationshipSets.map(({ sourcePart, relationships }) => [sourcePart, relationships]));
  const office = officePackageFromArchive(entries);
  const pictureBytes = (path: string) => {
    const resolved = office.resolvePartPath?.(path);
    return resolved === undefined ? undefined : entries.get(resolved);
  };
  const partTypes = new Map<string, string>(parts.flatMap(({path,contentType}) => contentType===undefined ? [] : [[path,contentType] as const]));
  // Native edit history may hold an inactive contour outside the serialized
  // drawing. Scope the command hint to this body snapshot and exclude it
  // from the document content used by layout, comparison and cold replay.
  const restorableBodyOutlines = new Set<string>();
  const parsed = parseWordContent({ ...office, restorableBodyOutlines, pictureBytes, readXmlPart, relationshipsBySource, partTypes }, addResource, documentPart);
  const word = bindWordIntrinsicFields(bindWordPropertyFields(parsed,properties),documentPart);
  for(const font of [...word.fonts,...(word.glossaryDefinitions?.fonts??[])])for(const variant of font.embeddings??[]){
    const bytes=entries.get(variant.partPath);
    if(!bytes)continue;
    const digest=fontDigests.get(bytes)??createHash('sha256').update(bytes).digest('hex');
    fontDigests.set(bytes,digest);
    Object.assign(variant,{sha256:digest});
  }
  const standard = docxStandardProfile(word.documentFamily);
  const expectedExtension = ({ document: '.docx', macroDocument: '.docm', template: '.dotx', macroTemplate: '.dotm' })[identity];
  return {
    word,
    standard,
    ...(restorableBodyOutlines.size ? { wordEditHints: { restorableBodyOutlines: [...restorableBodyOutlines] } } : {}),
    resources,
    wordPackage: {
      documentPart, identity, contentType, partCount: parts.length, expectedExtension,
      extensionMismatch: extname(filePath).toLowerCase() !== expectedExtension,
      schemaFamily: word.documentFamily, standard, missingTargets, invalidExternalUris,
      ...(word.partDiagnostics ? {partDiagnostics:word.partDiagnostics} : {}),
      contentTypeDiagnostics: [...(contentTypes.diagnostics ?? []),
        ...parts.filter((part)=>part.retainedDigest).map((part)=>({code:'missing-content-type',part:part.path}))], properties,
      ...(container.coreDiagnostics?.length ? {coreDiagnostics:container.coreDiagnostics} : {}),
      thumbnails: specialParts.thumbnails, signatures: signatureInspection.signatures,
      signatureOrigins: signatureInspection.origins, macros: specialParts.macros,
      embeddedObjects: specialParts.embeddedObjects, auxiliary,
    },
  };
}
