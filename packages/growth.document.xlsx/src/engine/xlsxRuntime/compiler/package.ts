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
import { channel } from 'node:diagnostics_channel';
import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { writeOoxmlArchive, cloneOoxmlResources, unchangedOoxmlResource } from '@mokrew/document/opc/opc/package';
import type { XlsxPackageSource } from '../ast/packageSource.js';
import { originalXlsxXmlPartBytes } from '../ast/xmlPart.js';
import { serializeXlsxXmlTree, xlsxXmlPartBytes } from '../opc/xmlPartBytes.js';
import { retainWorkbookCompatibilityLexicals } from '../spreadsheet/compatibilitySource.js';
import { validateXlsxPackageForSave } from '../spreadsheet/validation.js';
import { materializeXlsxWorkbookAst } from './workbook.js';

type WorkbookSnapshot = import('../spreadsheet/spreadsheetTypes.js').SpreadsheetSnapshot & { source: XlsxPackageSource };
type CompilationOptions = {
  mode?: 'incremental' | 'full';
  inspect?: (output: ReadonlyMap<string,Uint8Array>) => void;
  preserveCompatibility?: (entries: Map<string, Uint8Array>) => Map<string, Uint8Array>;
};

const archiveMetrics=channel('mokrew.xlsx.archive');
export function compileXlsxArchive(ast: WorkbookSnapshot, sourceEntries: ReadonlyMap<string, Uint8Array>,
  options = {}, { mode = 'incremental', preserveCompatibility, inspect }: CompilationOptions = {}) {
  if (ast?.kind !== 'xlsx.workbook-ast' || !ast.source) throw new TypeError('XLSX workbook AST is invalid');
  const signatureOrigin = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin';
  const signed = ast.source.signatureParts.length > 0
    || ast.source.relationships.some(({ type, mode }) => type === signatureOrigin && mode === 'Internal');
  if (mode === 'full' && signed) throw new Error('Remove digital signatures before fully compiling this XLSX');
  const paths=ast.source.parts.map(part=>part.path);
  const resources=cloneOoxmlResources(sourceEntries,paths);
  const detached=resources.size!==paths.length;
  for (const { path } of ast.source.parts) {
    if(resources.has(path))continue;
    const part = ast.source.xmlParts.get(path);
    const resource = part && originalXlsxXmlPartBytes(part);
    if (resource) resources.set(path, resource);
    else if (!part) throw new Error(`XLSX resource for compilation is missing: ${path}`);
  }
  // A caller may supply only the opaque resources. Reinsert reconstructed
  // XML in source order without forcing deferred binary members to load.
  const indexed=detached ? cloneOoxmlResources(resources,paths) : resources;
  const entries = materializeXlsxWorkbookAst(ast, indexed, options);
  if (mode === 'full') {
    for (const part of ast.source.xmlParts.values()) {
      // A semantic edit can already have emitted a different version of the part.
      const previous = indexed.get(part.path) ?? xlsxXmlPartBytes(part);
      if (!part.modified && equalBytes(entries.get(part.path), previous)) {
        entries.set(part.path, serializeXlsxXmlTree(part.tree));
      }
    }
  }
  const output = (preserveCompatibility ?? retainWorkbookCompatibilityLexicals(indexed))(entries);
  validateXlsxPackageForSave(output, indexed);
  if (signed && !isDeepStrictEqual(inspectOoxmlDigitalSignatures(indexed), inspectOoxmlDigitalSignatures(output))) {
    throw new Error('XLSX digital signature coverage or integrity would change on save');
  }
  inspect?.(output);
  const started=archiveMetrics.hasSubscribers ? performance.now() : undefined;
  const bytes=writeOoxmlArchive(output,{adaptive:true});
  if(started!==undefined)archiveMetrics.publish({ms:performance.now()-started,bytes:bytes.length});
  return bytes;
}

// The input has already been compiled from the requested AST revision.
// Repack only the container. Verify every member with the caller's archive
// limits before exposing this standalone copy, without advancing the session.
export function recompressXlsxArchive(input: Uint8Array, readParts: (bytes: Uint8Array) => ReadonlyMap<string, Uint8Array>) {
  const parts = readParts(input);
  const packed = writeOoxmlArchive(parts, { level: 9 });
  if (packed.byteLength >= input.byteLength) return input;
  const verified = readParts(packed);
  if (verified.size !== parts.size) throw new Error('压缩结果的部件校验失败');
  for (const [path, bytes] of parts) {
    if (!equalBytes(bytes, verified.get(path))) throw new Error('压缩结果的部件校验失败 ' + path);
  }
  return packed;
}

function equalBytes(left: Uint8Array | undefined, right: Uint8Array | undefined): boolean {
  return left !== undefined && right !== undefined && Buffer.from(left.buffer,left.byteOffset,left.byteLength).equals(right);
}

// Byte-level evidence is an explicit compiler product. Never run this during
// editing, planning or an Agent content query.
export function xlsxCompileReport(original: ReadonlyMap<string,Uint8Array>, output: ReadonlyMap<string,Uint8Array>,
  planned:ReadonlySet<string>, mode:'incremental'|'full') {
  const digest = (bytes:Uint8Array) => createHash('sha256').update(bytes).digest('hex');
  const parts: Array<{path:string;expected:boolean;status:'unchanged'|'created'|'modified'|'removed';bytes:number;before?:string|boolean;after?:string|boolean;reason?:string}> = [];
  let reusedBytes = 0;
  for (const path of [...new Set([...original.keys(), ...output.keys(), ...planned])].sort()) {
    const resource=unchangedOoxmlResource(original,output,path);
    if(resource){
      reusedBytes+=resource.size;
      const expected=planned.has(path);
      parts.push(Object.freeze({path,expected,status:'unchanged',bytes:resource.size,
        before:resource.digest,after:resource.digest,...(expected&&{reason:'candidate produced no net byte change'})}));
      continue;
    }
    const before = original.get(path), after = output.get(path);
    const identical = before === after || equalBytes(before,after);
    if (identical) reusedBytes += after?.length ?? 0;
    const status = identical ? 'unchanged' : !before ? 'created' : !after ? 'removed' : 'modified';
    const expected = planned.has(path);
    const beforeDigest=before && digest(before);
    parts.push(Object.freeze({path,expected,status,bytes:after?.length ?? 0,
      ...optionalField('before', beforeDigest), ...(after && {after:identical && beforeDigest !== undefined ? beforeDigest : digest(after)}),
      ...(identical && expected && {reason:'candidate produced no net byte change'})}));
  }
  const changed = parts.filter(part => part.status !== 'unchanged');
  return Object.freeze({mode,parts:Object.freeze(parts),reusedBytes,
    changed:Object.freeze(changed.map(part => part.path)),
    unplanned:Object.freeze(changed.filter(part => !part.expected).map(part => part.path))});
}
