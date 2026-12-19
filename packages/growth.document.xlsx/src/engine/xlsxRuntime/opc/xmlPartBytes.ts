import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { originalXlsxXmlPartBytes, type XlsxXmlPart, type XlsxXmlTree } from '../ast/xmlPart.js';

export function xlsxXmlPartBytes(part: XlsxXmlPart): Uint8Array {
  const original = part.modified ? undefined : originalXlsxXmlPartBytes(part);
  return original ?? serializeXlsxXmlTree(part.tree);
}

export function serializeXlsxXmlTree(tree: XlsxXmlTree): Uint8Array {
  return Buffer.from(serializeXlsxXmlText(tree), 'utf8');
}

export function serializeXlsxXmlText(tree: XlsxXmlTree): string {
  const { declaration } = tree as XlsxXmlTree & { declaration?: { encoding?: string } };
  const utf8 = declaration?.encoding ? { ...tree, declaration: { ...declaration, encoding: 'UTF-8' } } : tree;
  return serializeOoxmlXml(utf8, { preserveTextCarriageReturns: true });
}
