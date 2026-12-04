import { writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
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
  container: { parts: readonly { path: string }[]; signatureInspection: { signatures: readonly unknown[] } };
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
  validateCompiledTargets(entries, ast.sourceMissingTargets);
  return writeOoxmlArchive(entries);
}

function validateCompiledTargets(entries: ReadonlyMap<string, Uint8Array>, sourceMissingTargets: readonly MissingDocxTarget[]) {
  const model = parseOoxmlPackageModel(entries, { allowEquivalentDefaults: true });
  const key = ({ part, id, target }: MissingDocxTarget) => JSON.stringify([part, id, target]);
  // A save can preserve an unresolved source relationship, but must never create one.
  const sourceKeys = new Set(sourceMissingTargets.map(key));
  const missing = findMissingDocxTargets(entries, model.relationshipSets).find(target => !sourceKeys.has(key(target)));
  if (missing) throw new Error(`DOCX internal relationship target is missing: ${missing.part}#${missing.id} -> ${missing.target}`);
}
