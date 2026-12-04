// @ts-nocheck
import { createDocxDocumentAst } from '../ast/documentAst.js';
import { docxArchiveView } from '../opc/archiveView.js';
import { readWordPackage } from '../wordPackage.js';
import { parseDocxWordContent } from './wordContent.js';
import { readDocxXmlPart } from './xmlPart.js';

export function parseDocxDocumentAst(entries, filePath, parsedParts = []) {
  const parts = new Map(parsedParts.map(part => [part.path, part]));
  const archive = docxArchiveView(entries, parts);
  const readXmlPart = path => {
    let part = parts.get(path);
    if (!part) {
      part = readDocxXmlPart(path, archive);
      parts.set(path, part);
    }
    return part;
  };
  const container = readWordPackage(archive, readXmlPart);
  const mainPart = readXmlPart(container.documentPart);
  const content = parseDocxWordContent(archive, filePath, container, readXmlPart);
  return createDocxDocumentAst(container, mainPart, parts, content);
}
