import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { originalDocxXmlPartBytes, type DocxXmlPart } from '../ast/xmlPart.js';

export function docxXmlPartBytes(part: DocxXmlPart) {
  const original = originalDocxXmlPartBytes(part);
  if (original) return Buffer.from(original);
  const document = part.tree as DocxXmlPart['tree'] & { declaration?: { encoding?: string } };
  const declaration = document.declaration;
  const utf8Document = declaration?.encoding
    ? { ...document, declaration: { ...declaration, encoding: 'UTF-8' } }
    : document;
  return Buffer.from(serializeOoxmlXml(utf8Document), 'utf8');
}
