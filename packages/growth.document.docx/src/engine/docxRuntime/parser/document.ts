// @ts-nocheck
import { bindPartInventory } from '../ast/preservation.js';
import { docxStage } from '../diagnostics.js';
import { createDocxDocumentAst } from '../ast/documentAst.js';
import { docxArchiveView } from '../opc/archiveView.js';
import { readWordPackage } from './wordPackage.js';
import { parseDocxWordContent } from './wordContent.js';
import { docxXmlSourceCharacters, readDocxXmlPart } from './xmlPart.js';

// Keep malformed, retained XML opaque when an unrelated part is edited.
// Identical paths with replacement bytes get an independent parse.
const retainedErrors = new WeakMap<Uint8Array, Map<string, string>>();
export function parseDocxDocumentAst(entries, filePath, parsedParts: readonly import('../ast/xmlPart.js').DocxXmlPart[] = [], sourceMissingTargets,
  embeddedWorkbooks: readonly import('../ast/chartWorkbook.js').DocxWorkbook[] = [], sourceReferenceProblems?: readonly import('../ast/nativeReferences.js').ReferenceProblem[], signal?: AbortSignal) {
  docxStage('project-document');
  const parts = new Map(parsedParts.map(part => [part.path, part]));
  const archive = docxArchiveView(entries, parts, embeddedWorkbooks);
  const readXmlPart = (path, maxSourceCharacters) => {
    signal?.throwIfAborted();
    let part = parts.get(path);
    if (!part) {
      const source = entries.get(path);
      const prior = source && retainedErrors.get(source)?.get(path);
      if (prior) throw new Error(prior);
      try {
        part = readDocxXmlPart(path, archive, maxSourceCharacters);
      } catch (error) {
        if (source && error instanceof Error) {
          const failures = retainedErrors.get(source) ?? new Map();
          failures.set(path,error.message);
          retainedErrors.set(source,failures);
        }
        throw error;
      }
      if (part) parts.set(path, part);
    } else if (maxSourceCharacters !== undefined && (docxXmlSourceCharacters(part) ?? 0) > maxSourceCharacters) {
      return undefined;
    }
    return part;
  };
  const container = readWordPackage(archive, readXmlPart);
  const mainPart = readXmlPart(container.documentPart);
  const content = parseDocxWordContent(archive, filePath, container, readXmlPart);
  return bindPartInventory(createDocxDocumentAst(container, mainPart, parts, content, sourceMissingTargets, embeddedWorkbooks, sourceReferenceProblems), entries);
}
