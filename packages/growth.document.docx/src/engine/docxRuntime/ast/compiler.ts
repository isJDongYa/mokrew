import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DocxMainPart } from './mainPart.js';

export function compileDocxPackageEntries(part: DocxMainPart, resources: ReadonlyMap<string, Uint8Array>) {
  const entries = new Map([...resources].map(([path, bytes]) => [path, Buffer.from(bytes)]));
  if (part.modified) entries.set(part.path, compileDocxMainPart(part));
  return entries;
}

function compileDocxMainPart(part: DocxMainPart) {
  const document = part.tree as DocxMainPart['tree'] & { declaration?: { encoding?: string } };
  const declaration = document.declaration;
  const utf8Document = declaration?.encoding
    ? { ...document, declaration: { ...declaration, encoding: 'UTF-8' } }
    : document;
  return Buffer.from(serializeOoxmlXml(utf8Document), 'utf8');
}
