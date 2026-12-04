import { writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { isDeepStrictEqual } from 'node:util';
import type { DocxXmlPart } from '../ast/xmlPart.js';
import { findMissingDocxTargets, type MissingDocxTarget } from '../opc/missingTargets.js';
import { docxXmlPartBytes, serializeDocxXmlTree } from '../opc/xmlPartBytes.js';

type CompilationMode = 'incremental' | 'full';

export function compileDocxPackageEntries(parts: readonly DocxXmlPart[], resources: ReadonlyMap<string, Uint8Array>,
  mode: CompilationMode = 'incremental') {
  const entries = new Map([...resources].map(([path, bytes]) => [path, Buffer.from(bytes)]));
  for (const part of parts) {
    if (mode === 'full') entries.set(part.path, serializeDocxXmlTree(part));
    else if (part.modified || !entries.has(part.path)) entries.set(part.path, docxXmlPartBytes(part));
  }
  return entries;
}

type DocxPackageSnapshot = {
  xmlParts: readonly DocxXmlPart[];
  sourceMissingTargets: readonly MissingDocxTarget[];
  container: { parts: readonly { path: string }[]; signatureInspection: ReturnType<typeof inspectOoxmlDigitalSignatures> };
};

export function compileDocxArchive(ast: DocxPackageSnapshot, resources: ReadonlyMap<string, Uint8Array>,
  mode: CompilationMode = 'incremental') {
  if (mode === 'full' && ast.container.signatureInspection.signatures.length) {
    throw new Error('Remove digital signatures before fully compiling this DOCX');
  }
  const index = new Set(ast.container.parts.map(({ path }) => path));
  const entries = compileDocxPackageEntries(ast.xmlParts, resources, mode);
  for (const path of entries.keys()) if (!index.has(path)) entries.delete(path);
  for (const path of index) {
    if (!entries.has(path)) throw new Error(`DOCX resource for compilation is missing: ${path}`);
  }
  const model = parseOoxmlPackageModel(entries, { allowEquivalentDefaults: true });
  validateCompiledTargets(entries, model, ast.sourceMissingTargets);
  const expectedSignatures = ast.container.signatureInspection;
  const hasSignatureOrigin = model.relationshipSets.some(({ sourcePart, relationships }) => sourcePart === ''
    && relationships.some(({ type }: { type: string }) =>
      type === 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin'));
  if ((expectedSignatures.signatures.length || model.specialParts.signatures.length || hasSignatureOrigin)
    && !isDeepStrictEqual(inspectOoxmlDigitalSignatures(entries, model), expectedSignatures)) {
    throw new Error('DOCX digital signature coverage or integrity would change on save');
  }
  return writeOoxmlArchive(entries);
}

function validateCompiledTargets(entries: ReadonlyMap<string, Uint8Array>, model: ReturnType<typeof parseOoxmlPackageModel>,
  sourceMissingTargets: readonly MissingDocxTarget[]) {
  const key = ({ part, id, target }: MissingDocxTarget) => JSON.stringify([part, id, target]);
  // A save can preserve an unresolved source relationship, but must never create one.
  const sourceKeys = new Set(sourceMissingTargets.map(key));
  const missing = findMissingDocxTargets(entries, model.relationshipSets).find(target => !sourceKeys.has(key(target)));
  if (missing) throw new Error(`DOCX internal relationship target is missing: ${missing.part}#${missing.id} -> ${missing.target}`);
}
