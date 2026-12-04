import { childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE, parseOoxmlXml } from '@mokrew/document/opc/ooxml/index';
import type { parseRelationships } from '@mokrew/document/opc/projection/xml';
import type { DocxXmlPart } from '../ast/xmlPart.js';

const namespace = OOXML_NAMESPACE.word2012;
const relationshipType = 'http://schemas.microsoft.com/office/2011/relationships/people';
type Package = {
  hasPart(path: string): boolean;
  readText(path: string): string | undefined;
  readXmlPart?(path: string): DocxXmlPart;
};
type Person = { author: string; presence?: { providerId: string; userId: string } };

export function readWordPeople(pkg: Package, relationships: ReturnType<typeof parseRelationships>):
  { partPath: string; records: Person[] } | undefined {
  const relation = [...relationships.values()].find(entry => entry.type === relationshipType && entry.targetMode !== 'External');
  if (!relation || !pkg.hasPart(relation.target)) return undefined;
  const partPath = relation.target as string;
  const part = pkg.readXmlPart?.(partPath);
  const document = part?.tree ?? readSource();
  if (!document) return undefined;
  const root = childOoxmlElements(document, namespace, 'people')[0];
  if (!root) return undefined;
  const records: Person[] = [];
  for (const node of childOoxmlElements(root, namespace, 'person')) {
    const author: unknown = getOoxmlAttribute(node, namespace, 'author');
    if (typeof author !== 'string') continue;
    const contact = childOoxmlElements(node, namespace, 'presenceInfo')[0];
    const providerId: unknown = getOoxmlAttribute(contact, namespace, 'providerId');
    const userId: unknown = getOoxmlAttribute(contact, namespace, 'userId');
    records.push(typeof providerId === 'string' && typeof userId === 'string'
      ? { author, presence: { providerId, userId } } : { author });
  }
  return { partPath, records };

  function readSource() {
    const source = pkg.readText(partPath);
    return source ? parseOoxmlXml(source, partPath) : undefined;
  }
}
