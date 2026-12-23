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
export function parseDocxWordContent(entries: import('../ast/xmlPart.js').DocxArchiveReader, filePath: string, container: Record<string, any>, readXmlPart: (...args: any[]) => any) {
  const resources: Record<string, any> = {};
  const addResource = (partPath: string) => {
    const path = normalizePartPath(partPath);
    if (!path) return '';
    resources[path] ??= { id: path, path, mimeType: partTypes.get(path)?.startsWith('image/') ? partTypes.get(path) : getMimeTypeByPartPath(path), url: '' };
    return path;
  };
  const { documentPart, identity, contentType, contentTypes, parts, missingTargets, invalidExternalUris, properties,
    specialParts, signatureInspection, auxiliary } = container;
  const relationshipsBySource = new Map<string, readonly OoxmlPackageRelationship[]>(container.relationshipSets.map(({ sourcePart, relationships }: Record<string, any>) => [sourcePart, relationships]));
  const office = officePackageFromArchive(entries as OoxmlEntrySource);
  const pictureBytes = (path: string) => entries.get(office.resolvePartPath!(path)!);
  const partTypes = new Map<string, string>(parts.map(({path,contentType}: Record<string, any>) => [path,contentType]));
  // Native edit history may hold an inactive contour outside the serialized
  // drawing. Scope the command hint to this body snapshot and exclude it
  // from the document content used by layout, comparison and cold replay.
  const restorableBodyOutlines = new Set<string>();
  const parsed = parseWordContent({ ...office, restorableBodyOutlines, pictureBytes, readXmlPart, relationshipsBySource, partTypes }, addResource, documentPart) as ReturnType<typeof parseWordContent> & Parameters<typeof bindWordIntrinsicFields>[0];
  const word: Record<string, any> = bindWordIntrinsicFields(bindWordPropertyFields(parsed,properties) as Parameters<typeof bindWordIntrinsicFields>[0],documentPart);
  for(const font of [...word.fonts,...(word.glossaryDefinitions?.fonts??[])])for(const variant of font.embeddings??[]){
    const bytes=entries.get(variant.partPath);
    if(!bytes)continue;
    const digest=fontDigests.get(bytes)??createHash('sha256').update(bytes).digest('hex');
    fontDigests.set(bytes,digest);
    variant.sha256=digest;
  }
  const standard = docxStandardProfile(word.documentFamily);
  const expectedExtension = ({ document: '.docx', macroDocument: '.docm', template: '.dotx', macroTemplate: '.dotm' } as Record<string, string>)[identity];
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
        ...parts.filter((part: Record<string, any>)=>part.retainedDigest).map((part: Record<string, any>)=>({code:'missing-content-type',part:part.path}))], properties,
      ...(container.coreDiagnostics?.length ? {coreDiagnostics:container.coreDiagnostics} : {}),
      thumbnails: specialParts.thumbnails, signatures: signatureInspection.signatures,
      signatureOrigins: signatureInspection.origins, macros: specialParts.macros,
      embeddedObjects: specialParts.embeddedObjects, auxiliary,
    },
  };
}
