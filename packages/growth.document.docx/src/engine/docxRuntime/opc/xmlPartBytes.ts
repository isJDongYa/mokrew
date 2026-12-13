import { docxStage } from '../diagnostics.js';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { originalDocxXmlPartBytes, type DocxXmlPart } from '../ast/xmlPart.js';

export function docxXmlPartBytes(part: DocxXmlPart) {
  const original = originalDocxXmlPartBytes(part);
  return original ? Buffer.from(original) : serializeDocxXmlTree(part);
}

export function serializeDocxXmlTree(part: DocxXmlPart) {
  docxStage('encode-xml', part.path);
  const document = part.tree as DocxXmlPart['tree'] & { declaration?: { encoding?: string } };
  const declaration = document.declaration;
  const utf8Document = declaration?.encoding
    ? { ...document, declaration: { ...declaration, encoding: 'UTF-8' } }
    : document;
  return Buffer.from(serializeOoxmlXml(utf8Document), 'utf8');
}
