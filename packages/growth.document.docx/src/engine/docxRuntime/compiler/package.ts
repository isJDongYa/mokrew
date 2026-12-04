import { writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import type { DocxXmlPart } from '../ast/xmlPart.js';
import { docxXmlPartBytes } from '../opc/xmlPartBytes.js';

export function compileDocxPackageEntries(parts: readonly DocxXmlPart[], resources: ReadonlyMap<string, Uint8Array>) {
  const entries = new Map([...resources].map(([path, bytes]) => [path, Buffer.from(bytes)]));
  for (const part of parts) {
    if (part.modified || !entries.has(part.path)) entries.set(part.path, docxXmlPartBytes(part));
  }
  return entries;
}

type DocxPackageSnapshot = {
  xmlParts: readonly DocxXmlPart[];
  container: { parts: readonly { path: string }[] };
};

export function compileDocxArchive(ast: DocxPackageSnapshot, resources: ReadonlyMap<string, Uint8Array>) {
  const index = new Set(ast.container.parts.map(({ path }) => path));
  const entries = compileDocxPackageEntries(ast.xmlParts, resources);
  for (const path of entries.keys()) if (!index.has(path)) entries.delete(path);
  for (const path of index) {
    if (!entries.has(path)) throw new Error(`DOCX resource for compilation is missing: ${path}`);
  }
  return writeOoxmlArchive(entries);
}
