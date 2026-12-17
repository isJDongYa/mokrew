import { childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE, parseOoxmlXml } from '@mokrew/document/opc/ooxml/index';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import { internalDocxTarget } from './opc/internalTarget.js';
import type { DocxXmlPart } from './ast/xmlPart.js';

type Key = { column: number; tag: string };
type Digest = { hash: number };
export type WordRecipientRule = { active: boolean } & (Key | Digest);
type WordChild = Parameters<typeof getOoxmlAttribute>[0];
type Relationship = { id: string; type: string; target: string; resolvedTarget?: string; targetMode?: string };
export type WordMergePartReader = {
  readText(path: string): string | undefined | null;
  hasPart?(path: string): boolean;
  partTypes?: ReadonlyMap<string, string>;
  readXmlPart?(path: string, maxSourceCharacters: number): DocxXmlPart | undefined;
  relationshipsBySource?: ReadonlyMap<string, readonly Relationship[]>;
};
export const maxWordRecipientRuleCharacters = 5 * 1024 * 1024;

const microsoftWordNamespace = 'http://schemas.microsoft.com/office/word/2006/wordml';
export const wordMergeRelationshipNamespace = (wordNamespace: string) =>
  wordNamespace === OOXML_NAMESPACE.strictWordprocessingml ? OOXML_NAMESPACE.strictRelationshipAttributes
    : wordNamespace === OOXML_NAMESPACE.wordprocessingml ? OOXML_NAMESPACE.relationshipAttributes : undefined;

export function wordMergeReferenceId(element: WordChild) {
  if (!element) return;
  const namespace = wordMergeRelationshipNamespace(element.name.namespaceUri);
  if (namespace) return getOoxmlAttribute(element, namespace, 'id');
}

// The recipient part and the reference in mail-merge settings use both names in published documents.
export function wordMergeRelationshipRole(type: string, wordNamespace: string) {
  const namespace = wordMergeRelationshipNamespace(wordNamespace);
  if (!namespace) return;
  if (type === namespace + '/mailMergeSource') return 'data';
  if (type === namespace + '/mailMergeHeaderSource') return 'header';
  if (type === namespace + '/recipientData' || type === namespace + '/mailMergeRecipientData') return 'recipients';
}

export function readWordMergeRelationship(pkg: WordMergePartReader, settingsPart: string, id: string) {
  if (!pkg.relationshipsBySource) return parseRelationships(pkg, settingsPart).get(id) as Relationship | undefined;
  const matches = pkg.relationshipsBySource.get(settingsPart)?.filter(item => item.id === id);
  if (matches?.length !== 1) return;
  const relation = matches[0];
  return relation && { ...relation, target: relation.resolvedTarget ?? relation.target };
}

// The legacy Microsoft vocabulary and the standard vocabulary use distinct
// content types. A part of an unrelated kind must not supply recipient rules.
export function wordRecipientPart(pkg: WordMergePartReader, relation: Relationship | undefined, wordNamespace: string) {
  const path = internalDocxTarget(relation);
  if (!path || !relation || wordMergeRelationshipRole(relation.type, wordNamespace) !== 'recipients') return;
  const type = pkg.partTypes?.get(path);
  const legacy = type === 'application/vnd.ms-word.mailMergeRecipientData+xml';
  if (pkg.partTypes && !legacy && type !== 'application/vnd.openxmlformats-officedocument.wordprocessingml.mailMergeRecipientData+xml') return;
  let document;
  if (pkg.readXmlPart && pkg.hasPart) {
    if (!pkg.hasPart(path)) return;
    document = pkg.readXmlPart(path, maxWordRecipientRuleCharacters)?.tree;
  } else {
    const source = pkg.readText(path);
    if (source && source.length <= maxWordRecipientRuleCharacters) document = parseOoxmlXml(source, path);
  }
  if (!document) return;
  const root = [OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml, microsoftWordNamespace]
    .map(namespace => childOoxmlElements(document, namespace, 'recipients')[0]).find(Boolean);
  if (!root) return;
  const ns = root.name.namespaceUri;
  if (ns !== microsoftWordNamespace && ns !== wordNamespace) return;
  if (pkg.partTypes && legacy !== (ns === microsoftWordNamespace)) return;
  return { path, root };
}

export function parseWordRecipientRules(pkg: WordMergePartReader, settingsPart: string, odso: WordChild) {
  if (!odso) return [];
  const references = childOoxmlElements(odso, odso.name.namespaceUri, 'recipientData');
  if (references.length !== 1) return [];
  const id = wordMergeReferenceId(references[0]);
  const relation = id ? readWordMergeRelationship(pkg, settingsPart, id) : undefined;
  const root = wordRecipientPart(pkg, relation, odso.name.namespaceUri)?.root;
  if (!root) return [];
  const ns = root.name.namespaceUri;
  const rules: WordRecipientRule[] = [];
  for (const record of childOoxmlElements(root, ns, 'recipientData').slice(0, 10_000)) {
    const value = (name: string) => getOoxmlAttribute(childOoxmlElements(record, ns, name)[0], ns, 'val');
    const activeText = value('active');
    const active = activeText === undefined || !/^(?:false|0|off)$/iu.test(activeText);
    const hash = value('hash');
    if (hash !== undefined && /^-?[0-9]{1,10}$/u.test(hash)) {
      const parsed = Number(hash);
      if (parsed >= -2_147_483_648 && parsed <= 0xffff_ffff) rules.push({ active, hash: parsed >>> 0 });
      continue;
    }
    const column = value('column');
    const tag = value('uniqueTag')?.replace(/\s/gu, '');
    if (column !== undefined && /^[0-9]{1,5}$/u.test(column) && tag && tag.length <= 131_072
      && tag.length % 4 === 0 && /^[a-z0-9+/]+={0,2}$/iu.test(tag)) {
      rules.push({ active, column: Number(column), tag });
    }
  }
  return rules;
}

function mix(previous: number, addition: number) {
  const exact = (Math.imul(131, previous) + addition) >>> 0;
  return exact >= 4_294_967_291 ? exact - 4_294_967_291 : exact;
}

export function wordMergeRowHash(row: readonly string[]): number {
  let combined = 0;
  for (const cell of row) {
    let hashed = 0;
    for (let index = 0; index < cell.length; index++) hashed = mix(hashed, cell.charCodeAt(index));
    if (hashed) combined = mix(combined, hashed);
  }
  return combined;
}

export function wordUniqueTagFallback(hash: number) {
  const tag = Buffer.alloc(128);
  tag.writeUInt32LE(hash);
  return tag.toString('base64');
}

export function wordExcludedRecipients(records: readonly string[][], rules: readonly WordRecipientRule[]) {
  if (!rules.length) return [];
  const hashes = new Map<number, boolean>();
  const byColumn = new Map<number, Map<string, boolean>>();
  const emptyColumns = new Map<number, boolean>();
  for (const rule of rules) {
    if ('hash' in rule) {
      hashes.set(rule.hash, rule.active);
      continue;
    }
    const bytes = Buffer.from(rule.tag, 'base64');
    if (!emptyColumns.has(rule.column)) emptyColumns.set(rule.column, records.every(row => !row[rule.column]));
    if (bytes.length === 128 && !bytes.subarray(4).some(Boolean)
      && (rule.column === 62 || emptyColumns.get(rule.column))) {
      hashes.set(bytes.readUInt32LE(), rule.active);
      continue;
    }
    const values = byColumn.get(rule.column) ?? new Map<string, boolean>();
    values.set(rule.tag, rule.active);
    byColumn.set(rule.column, values);
  }
  return records.flatMap((row, index) => {
    const hashed = hashes.size ? hashes.get(wordMergeRowHash(row)) : undefined;
    if (hashed !== undefined) return hashed ? [] : [index];
    for (const [column, values] of byColumn) {
      const cell = row[column];
      if (!cell) continue;
      const utf8 = Buffer.from(cell, 'utf8').toString('base64');
      const utf16 = Buffer.from(cell, 'utf16le').toString('base64');
      const active = values.get(utf8) ?? values.get(utf16);
      if (active !== undefined) return active ? [] : [index];
    }
    return [];
  });
}
