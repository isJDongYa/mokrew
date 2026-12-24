/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import type { OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import type { WordRecipientProblem, WordRecipientRule } from './ast/mailMerge.js';
export type { WordRecipientProblem, WordRecipientRule } from './ast/mailMerge.js';
import { childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE, parseOoxmlXml } from '@mokrew/document/opc/ooxml/index';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import { internalDocxTarget } from './opc/internalTarget.js';

type WordChild = OoxmlXmlElement | undefined;
type Relationship = { id: string; type: string; target: string; resolvedTarget?: string; targetMode?: string };
export type WordMergePartReader = {
  readText(path: string): string | undefined | null;
  hasPart?(path: string): boolean;
  partTypes?: ReadonlyMap<string, string>;
  resolvePartPath?(path: string): string | undefined;
  peekXmlTree?(path:string): OoxmlXmlDocument | undefined;
  readXmlPart?(path: string, maxSourceCharacters?: number): {tree:OoxmlXmlDocument};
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
  return undefined;
}

// The recipient part and the reference in mail-merge settings use both names in published documents.
export function wordMergeRelationshipRole(type: string, wordNamespace: string) {
  const namespace = wordMergeRelationshipNamespace(wordNamespace);
  if (!namespace) return;
  if (type === namespace + '/mailMergeSource') return 'data';
  if (type === namespace + '/mailMergeHeaderSource') return 'header';
  if (type === namespace + '/recipientData' || type === namespace + '/mailMergeRecipientData') return 'recipients';
  return undefined;
}

export function readWordMergeRelationship(pkg: WordMergePartReader, settingsPart: string, id: string) {
  if (!pkg.relationshipsBySource) return parseRelationships({
    ...pkg, readText:path=>pkg.readText(path) ?? null,
    hasPart:path=>pkg.hasPart?.(path) ?? true,
  }, settingsPart).get(id);
  const matches = pkg.relationshipsBySource.get(settingsPart)?.filter(item => item.id === id);
  if (matches?.length !== 1) return;
  const relation = matches[0];
  return relation && { ...relation, target: relation.resolvedTarget ?? relation.target };
}

const standardType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.mailMergeRecipientData+xml';
const legacyType = 'application/vnd.ms-word.mailMergeRecipientData+xml';
type RecipientBinding = { path?: string; root?: NonNullable<WordChild>; problem?: WordRecipientProblem };

// A missing selection means all rows. An invalid selection cannot imply consent
// to merge all rows, even when the embedded table itself parses successfully.
export function wordRecipientBinding(pkg: WordMergePartReader, settingsPart: string, odso: WordChild): RecipientBinding {
  if (!odso) return {};
  const wordNamespace = odso.name.namespaceUri;
  const references = childOoxmlElements(odso, wordNamespace, 'recipientData');
  if (!references.length) return {};
  if (references.length !== 1) return { problem: 'ambiguous' };
  const id = wordMergeReferenceId(references[0]);
  const relation = id && readWordMergeRelationship(pkg, settingsPart, id);
  if (!relation || wordMergeRelationshipRole(relation.type, wordNamespace) !== 'recipients')
    return { problem: 'unresolved' };
  const path = internalDocxTarget(relation);
  if (!path || (relation.targetMode !== undefined && relation.targetMode !== 'Internal'))
    return { problem: 'invalid-target' };
  const type = pkg.partTypes?.get(path);
  const legacy = type === legacyType;
  if (pkg.partTypes) {
    if (!legacy && type !== standardType) return { problem: 'invalid-part' };
    for (const [other, contentType] of pkg.partTypes) {
      if (other !== path && (contentType === standardType || contentType === legacyType)
          && (!pkg.hasPart || pkg.hasPart(other))) return { problem: 'ambiguous' };
    }
  }
  let document: OoxmlXmlDocument | undefined;
  if (pkg.readXmlPart && pkg.hasPart) {
    if (!pkg.hasPart(path)) return { problem: 'invalid-target' };
    document = pkg.readXmlPart(path, maxWordRecipientRuleCharacters)?.tree;
  } else {
    const source = pkg.readText(path);
    if (source && source.length <= maxWordRecipientRuleCharacters) document = parseOoxmlXml(source, path);
  }
  if (!document) return { problem: 'invalid-part' };
  const root = [OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml, microsoftWordNamespace]
    .map(namespace => childOoxmlElements(document, namespace, 'recipients')[0]).find(Boolean);
  if (!root) return { problem: 'invalid-part' };
  const ns = root.name.namespaceUri;
  if (ns !== microsoftWordNamespace && ns !== wordNamespace) return { problem: 'invalid-part' };
  if (pkg.partTypes && legacy !== (ns === microsoftWordNamespace)) return { problem: 'invalid-part' };
  return { path, root };
}

export function parseWordRecipientRules(pkg: WordMergePartReader, settingsPart: string, odso: WordChild) {
  const { root } = wordRecipientBinding(pkg, settingsPart, odso);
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
