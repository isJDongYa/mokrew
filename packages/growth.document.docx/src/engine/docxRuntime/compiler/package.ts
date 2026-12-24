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
import { optionalField } from '@mokrew/contracts/field-values';
import { assertTextMarkup, type retainTextMarkup } from '../ast/textPreservation.js';
import { readDocxPackageModel } from '../opc/xmlPolicy.js';
import { assertDocxProjection } from '../ast/projectionBinding.js';
import { assertDocxReferences, type ReferenceProblem } from '../ast/nativeReferences.js';
import type { DocxWorkbook } from '../ast/chartWorkbook.js';
import { createChartWorkbook } from '@mokrew/document/drawing/chart-creation';
import { writeChartWorkbook } from '@mokrew/document/drawing/chart-workbook';
import { docxStage } from '../diagnostics.js';
import { writeOoxmlArchive, writeOoxmlArchiveFromParts, type OoxmlCompressedPart } from '@mokrew/document/opc/opc/package';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { isDeepStrictEqual } from 'node:util';
import { DocxPartStore } from '../opc/partStore.js';
import { refreshStoreChecksums, type BindingControl } from '../wordBindingChecksum.js';
import { createDocxXmlPartDraft, originalDocxXmlPartBytes, type DocxXmlPart } from '../ast/xmlPart.js';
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
  kind?:string;word?:{contentControls?:readonly BindingControl[]};mainPart?:{path:string;tree:object};
  embeddedWorkbooks?: readonly DocxWorkbook[];
  xmlParts: readonly DocxXmlPart[];
  sourceTextMarkup?: ReturnType<typeof retainTextMarkup>;
  sourceMissingTargets: readonly MissingDocxTarget[];
  sourceReferenceProblems?: readonly ReferenceProblem[];
  container: { documentPart?: string; contentType?: string; parts: readonly { path: string; contentType?: string }[]; signatureInspection: ReturnType<typeof inspectOoxmlDigitalSignatures> };
};

export function compileDocxArchive(ast: DocxPackageSnapshot, resources: ReadonlyMap<string, Uint8Array>,
  mode: CompilationMode = 'incremental', reuse?: { entries: ReadonlyMap<string, Uint8Array>; compressed: ReadonlyMap<string, OoxmlCompressedPart> },level:6|9=6) {
  docxStage('compile-archive', mode);
  if (mode === 'full' && ast.container.signatureInspection.signatures.length) {
    throw new Error('Remove digital signatures before fully compiling this DOCX');
  }
  const index = new Set(ast.container.parts.map(({ path }) => path));
  const entries = packageEntries(ast.xmlParts, resources, mode, false, ast.embeddedWorkbooks);
  if(mode==='full'){
    const source=ast.word;
    const part=(path:string)=>ast.xmlParts.find(item=>item.path===path);
    const requiredPart = (path: string) => {
      const source = part(path);
      if (!source) throw new Error('Missing DOCX binding part ' + path);
      return source;
    };
    // Full compilation can normalize declaration quotes and line endings,
    // even when the bound data did not change in the editor.
    refreshStoreChecksums(source?.contentControls,path=>{
      const bytes=entries.get(path),before=resources.get(path);
      return bytes && (!before||!Buffer.from(before).equals(bytes))?{bytes,...optionalField('before', part(path))}:undefined;
    },{
      readPart:path=>createDocxXmlPartDraft(requiredPart(path)).tree,
      write:(path,tree)=>entries.set(path,serializeDocxXmlTree({...requiredPart(path),tree})),
    });
  }
  for (const path of entries.keys()) if (!index.has(path)) entries.delete(path);
  for (const path of index) {
    if (!entries.has(path)) throw new Error(`DOCX resource for compilation is missing: ${path}`);
  }
  const { model, documentPart, contentType, parts } = readDocxPackageModel(entries);
  if (documentPart !== ast.container.documentPart || contentType !== ast.container.contentType) {
    throw new Error('DOCX compiled main part does not match the AST');
  }
  const expected = new Map(ast.container.parts.map(p => [p.path, p.contentType]));
  for (const part of parts) {
    if (part.contentType !== expected.get(part.path)) throw new Error('DOCX compiled content type differs from the AST for ' + part.path);
  }
  validateCompiledTargets(entries, model, ast.sourceMissingTargets);
  assertDocxReferences(ast.xmlParts, model.relationshipSets, ast.sourceReferenceProblems, parts);
  // Prefer the exact broken relationship or range if a malformed snapshot
  // also lost its projection binding. Neither may reach the archive writer.
  assertDocxProjection(ast);
  assertTextMarkup(ast, {relationshipSets: model.relationshipSets, parts}, entries,
    {kind:'compiled',encode:mode==='full'?serializeDocxXmlTree:docxXmlPartBytes});
  const expectedSignatures = ast.container.signatureInspection;
  const hasSignatureOrigin = model.relationshipSets.some(({ sourcePart, relationships }) => sourcePart === ''
    && relationships.some(({ type }: { type: string }) =>
      type === 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin'));
  if ((expectedSignatures.signatures.length || model.specialParts.signatures.length || hasSignatureOrigin)
    && !isDeepStrictEqual(inspectOoxmlDigitalSignatures(entries, model), expectedSignatures)) {
    throw new Error('DOCX digital signature coverage or integrity would change on save');
  }
  // A caller may supply a detached resource map. An untouched XML part is
  // normally reused from that map, so bind the main bytes to the parsed tree
  // before publishing. Edited and full-mode parts already come from the AST.
  if (mode === 'incremental') {
    const main = ast.xmlParts.find(part => part.path === documentPart);
    const bytes = main && !main.modified ? originalDocxXmlPartBytes(main) : undefined;
    const output = bytes && entries.get(documentPart);
    if (bytes && bytes !== output && (!output || Buffer.compare(bytes, output) !== 0))
      throw Object.assign(new Error('DOCX compiled main XML does not match the AST: ' + documentPart),
        { code: 'docx-main-mismatch', part: documentPart });
  }
  if (reuse && mode === 'incremental') {
    const output = writeOoxmlArchiveFromParts(entries, reuse.entries, reuse.compressed,
      entries instanceof DocxPartStore ? (path,source) => entries.reusePayload(path,source) : undefined);
    docxStage('reuse-parts', output.reusedParts.length);
    return output.bytes;
  }
  return writeOoxmlArchive(entries,{level});
}

function validateCompiledTargets(entries: ReadonlyMap<string, Uint8Array>, model: ReturnType<typeof readDocxPackageModel>['model'],
  sourceMissingTargets: readonly MissingDocxTarget[]) {
  const key = ({ part, id, target }: MissingDocxTarget) => JSON.stringify([part, id, target]);
  // A save can preserve an unresolved source relationship, but must never create one.
  const sourceKeys = new Set(sourceMissingTargets.map(key));
  const missing = findMissingDocxTargets(entries, model.relationshipSets).find(target => !sourceKeys.has(key(target)));
  if (missing) throw new Error(`DOCX internal relationship target is missing: ${missing.part}#${missing.id} -> ${missing.target}`);
}
