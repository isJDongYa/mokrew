import { assertDocxProjection } from '../ast/projectionBinding.js';
import { assertDocxReferences, type ReferenceProblem } from '../ast/nativeReferences.js';
import type { DocxWorkbook } from '../ast/chartWorkbook.js';
import { createChartWorkbook } from '@mokrew/document/drawing/chart-creation';
import { writeChartWorkbook } from '@mokrew/document/drawing/chart-workbook';
import { docxStage } from '../diagnostics.js';
import { writeOoxmlArchive, writeOoxmlArchiveFromParts, type OoxmlCompressedPart } from '@mokrew/document/opc/opc/package';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { isDeepStrictEqual } from 'node:util';
import { DocxPartStore } from '../opc/partStore.js';
import type { DocxXmlPart } from '../ast/xmlPart.js';
import { findMissingDocxTargets, type MissingDocxTarget } from '../opc/missingTargets.js';
import { docxXmlPartBytes, serializeDocxXmlTree } from '../opc/xmlPartBytes.js';

type CompilationMode = 'incremental' | 'full';

export function compileDocxPackageEntries(parts: readonly DocxXmlPart[], resources: ReadonlyMap<string, Uint8Array>,
  mode: CompilationMode = 'incremental', children: readonly DocxWorkbook[] = []) {
  return packageEntries(parts, resources, mode, true, children);
}

export function compileDocxWorkbook(child: DocxWorkbook, resources: ReadonlyMap<string, Uint8Array>) {
  const bytes = child.seed ? createChartWorkbook(child.seed.series, child.seed.strict).bytes : resources.get(child.path);
  if (!bytes) throw new Error('Missing embedded chart workbook');
  return child.changes.length ? writeChartWorkbook(bytes, child.changes) : bytes;
}

function packageEntries(parts: readonly DocxXmlPart[], resources: ReadonlyMap<string, Uint8Array>,
  mode: CompilationMode, copy: boolean, children: readonly DocxWorkbook[] = []) {
  docxStage('compile-parts', mode);
  const lazy = !copy && mode==='incremental' && resources instanceof DocxPartStore;
  const entries = lazy ? resources.fork() : new Map<string, Uint8Array>();
  if (!lazy) for (const [path, bytes] of resources) entries.set(path, copy ? Buffer.from(bytes) : bytes);
  for (const part of parts) {
    if (mode === 'full') entries.set(part.path, serializeDocxXmlTree(part));
    else if (part.modified || !entries.has(part.path)) entries.set(part.path, docxXmlPartBytes(part));
  }
  for (const child of children) entries.set(child.path, compileDocxWorkbook(child, resources));
  return entries;
}

type DocxPackageSnapshot = {
  kind?:string;word?:object;mainPart?:{path:string;tree:object};
  embeddedWorkbooks?: readonly DocxWorkbook[];
  xmlParts: readonly DocxXmlPart[];
  sourceMissingTargets: readonly MissingDocxTarget[];
  sourceReferenceProblems?: readonly ReferenceProblem[];
  container: { parts: readonly { path: string }[]; signatureInspection: ReturnType<typeof inspectOoxmlDigitalSignatures> };
};

export function compileDocxArchive(ast: DocxPackageSnapshot, resources: ReadonlyMap<string, Uint8Array>,
  mode: CompilationMode = 'incremental', reuse?: { entries: ReadonlyMap<string, Uint8Array>; compressed: ReadonlyMap<string, OoxmlCompressedPart> }) {
  docxStage('compile-archive', mode);
  if (mode === 'full' && ast.container.signatureInspection.signatures.length) {
    throw new Error('Remove digital signatures before fully compiling this DOCX');
  }
  const index = new Set(ast.container.parts.map(({ path }) => path));
  const entries = packageEntries(ast.xmlParts, resources, mode, false, ast.embeddedWorkbooks);
  for (const path of entries.keys()) if (!index.has(path)) entries.delete(path);
  for (const path of index) {
    if (!entries.has(path)) throw new Error(`DOCX resource for compilation is missing: ${path}`);
  }
  const model = parseOoxmlPackageModel(entries, { allowEquivalentDefaults: true });
  validateCompiledTargets(entries, model, ast.sourceMissingTargets);
  assertDocxReferences(ast.xmlParts, model.relationshipSets, ast.sourceReferenceProblems);
  // Prefer the exact broken relationship or range if a malformed snapshot
  // also lost its projection binding. Neither may reach the archive writer.
  assertDocxProjection(ast);
  const expectedSignatures = ast.container.signatureInspection;
  const hasSignatureOrigin = model.relationshipSets.some(({ sourcePart, relationships }) => sourcePart === ''
    && relationships.some(({ type }: { type: string }) =>
      type === 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin'));
  if ((expectedSignatures.signatures.length || model.specialParts.signatures.length || hasSignatureOrigin)
    && !isDeepStrictEqual(inspectOoxmlDigitalSignatures(entries, model), expectedSignatures)) {
    throw new Error('DOCX digital signature coverage or integrity would change on save');
  }
  if (reuse && mode === 'incremental') {
    const output = writeOoxmlArchiveFromParts(entries, reuse.entries, reuse.compressed,
      entries instanceof DocxPartStore ? (path,source) => entries.reusePayload(path,source) : undefined);
    docxStage('reuse-parts', output.reusedParts.length);
    return output.bytes;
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
