import type { DocxArchiveReader, DocxXmlPart } from '../ast/xmlPart.js';
import { docxXmlPartBytes } from './xmlPartBytes.js';

export function docxArchiveView(resources: DocxArchiveReader, parts: ReadonlyMap<string, DocxXmlPart>): DocxArchiveReader {
  const added = [...parts.keys()].filter(path => !resources.has(path));
  const compiled = new Map<string, Buffer>();
  return {
    size: resources.size + added.length,
    keys: () => new Set([...resources.keys(), ...added]).keys(),
    has: path => parts.has(path) || resources.has(path),
    get(path) {
      const part = parts.get(path);
      const source = resources.get(path);
      if (!part || !part.modified && source) return source;
      let bytes = compiled.get(path);
      if (!bytes) {
        bytes = docxXmlPartBytes(part);
        compiled.set(path, bytes);
      }
      return bytes;
    },
  };
}
