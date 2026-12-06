import { isDeepStrictEqual } from 'node:util';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import type { XlsxPackageSource } from '../ast/packageSource.js';
import { originalXlsxXmlPartBytes } from '../ast/xmlPart.js';
import { serializeXlsxXmlTree, xlsxXmlPartBytes } from '../opc/xmlPartBytes.js';
import { retainWorkbookCompatibilityLexicals } from '../spreadsheet/compatibilitySource.js';
import { validateXlsxPackageForSave } from '../spreadsheet/validation.js';
import { materializeXlsxWorkbookAst } from './workbook.js';

type WorkbookSnapshot = {
  kind: 'xlsx.workbook-ast';
  source: XlsxPackageSource;
};
type CompilationOptions = {
  mode?: 'incremental' | 'full';
  preserveCompatibility?: (entries: Map<string, Uint8Array>) => Map<string, Uint8Array>;
};

export function compileXlsxArchive(ast: WorkbookSnapshot, sourceEntries: ReadonlyMap<string, Uint8Array>,
  options = {}, { mode = 'incremental', preserveCompatibility }: CompilationOptions = {}) {
  if (ast?.kind !== 'xlsx.workbook-ast' || !ast.source) throw new TypeError('XLSX workbook AST is invalid');
  const signatureOrigin = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin';
  const signed = ast.source.signatureParts.length > 0
    || ast.source.relationships.some(({ type, mode }) => type === signatureOrigin && mode === 'Internal');
  if (mode === 'full' && signed) throw new Error('Remove digital signatures before fully compiling this XLSX');
  const indexed = new Map<string, Uint8Array>();
  for (const { path } of ast.source.parts) {
    const part = ast.source.xmlParts.get(path);
    const resource = sourceEntries.get(path) ?? (part && originalXlsxXmlPartBytes(part));
    if (resource) indexed.set(path, resource);
    else if (!part) throw new Error(`XLSX resource for compilation is missing: ${path}`);
  }
  const entries = materializeXlsxWorkbookAst(ast, indexed, options) as Map<string, Uint8Array>;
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
  validateXlsxPackageForSave(output);
  if (signed && !isDeepStrictEqual(inspectOoxmlDigitalSignatures(indexed), inspectOoxmlDigitalSignatures(output))) {
    throw new Error('XLSX digital signature coverage or integrity would change on save');
  }
  return writeOoxmlArchive(output) as Buffer;
}

function equalBytes(left: Uint8Array | undefined, right: Uint8Array | undefined): boolean {
  return left !== undefined && right !== undefined && Buffer.from(left).equals(right);
}
