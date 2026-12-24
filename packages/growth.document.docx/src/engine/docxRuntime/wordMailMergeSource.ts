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
import { isObject } from '@mokrew/contracts/field-values';
import type { WordMailMergeSource, MergeMappings, HeaderProblem } from './ast/mailMerge.js';
export type { WordMailMergeSource } from './ast/mailMerge.js';
import { posix } from 'node:path';
import { type OoxmlXmlElement, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { parseWordRecipientRules, readWordMergeRelationship, wordMergeReferenceId, wordMergeRelationshipRole, wordExcludedRecipients, type WordMergePartReader, type WordRecipientProblem } from './wordRecipientRules.js';

export const maxWordMailMergeSourceBytes = 4 * 1024 * 1024;
// Word reads its predefined data mappings by their position in w:odso.
export const wordRecipientRoles = [
  'Unique', 'Title', 'First Name', 'Middle Name', 'Last Name', 'Suffix', 'Nickname', 'Job Title', 'Company',
  'Address 1', 'Address 2', 'City', 'State', 'Postal Code', 'Country or Region', 'Business Phone', 'Business Fax',
  'Home Phone', 'Home Fax', 'E-mail Address', 'Web Page', 'Spouse Courtesy Title', 'Spouse First Name', 'Spouse Middle Name',
  'Spouse Last Name', 'Spouse Nickname', 'Ruby First Name', 'Ruby Last Name', 'Address 3', 'Department',
] as const;
type RecipientRole = typeof wordRecipientRoles[number];
type WordMergeTable = { columns: string[]; records: string[][] };
type WordPackage = WordMergePartReader & { readBuffer(path: string): Uint8Array | null };
type NativeMergeSettings = { headerSource?: { id: string }; odso?: { recipientProblem?: WordRecipientProblem; fieldMappings?: Array<{ name?: string; column?: number; mappedName?: string }> } };
const knownRoles = new Set<string>([...wordRecipientRoles, 'Courtesy Title']);

const roleAliases: Partial<Record<RecipientRole, string[]>> = {
  'Unique': ['id', 'recordid', 'recipientid', 'key'], 'Title': ['courtesytitle', 'salutation', 'prefix', 'honorific'], 'First Name': ['first', 'firstname', 'givenname'],
  'Middle Name': ['middle', 'middlename'], 'Last Name': ['last', 'surname', 'familyname', 'lastname'],
  'Suffix': ['generational'], 'Company': ['organisation', 'organization', 'organisationname', 'companyname'],
  'Address 1': ['address', 'address1', 'street', 'streetaddress', 'addressline1'],
  'Address 2': ['address2', 'unit', 'addressline2'], 'Address 3': ['address3', 'addressline3'],
  'City': ['town', 'city', 'locality'], 'State': ['state', 'region', 'province', 'county'],
  'Postal Code': ['postal', 'zip', 'zipcode', 'postcode', 'postalcode'],
  'Country or Region': ['country', 'countryregion', 'countryorregion'],
  'E-mail Address': ['email', 'emailaddress', 'mail', 'recipientemail'],
};

const columnKey = (name: string) => name.trim().toLowerCase();
const matchingRoleKey = (name: string) => columnKey(name).replace(/[^\p{L}\p{N}]/gu, '');
const predefinedRole = new Map<string, RecipientRole>(wordRecipientRoles.map(role => [matchingRoleKey(role), role]));
predefinedRole.set('courtesytitle', 'Title');

export function defaultWordMergeMappings(columns: string[]): MergeMappings {
  const candidates = new Map(columns.map(column => [matchingRoleKey(column), column]));
  const mappings: MergeMappings = {};
  Reflect.setPrototypeOf(mappings, null);
  for (const role of wordRecipientRoles) {
    const value = [matchingRoleKey(role), ...(roleAliases[role] ?? [])].map(alias => candidates.get(alias)).find(Boolean);
    if (value) mappings[role] = value;
  }
  return mappings;
}

export function wordMailMergeMappings(input: unknown, columns: string[], referenced: readonly string[] = []): MergeMappings {
  if (!isObject(input)) throw new TypeError('Invalid DOCX mail merge mappings');
  const allowed = new Set(columns);
  const aliases = new Set(referenced);
  const mappings: MergeMappings = {};
  Reflect.setPrototypeOf(mappings, null);
  for (const [role, value] of Object.entries(input)) {
    if ((!knownRoles.has(role) && !aliases.has(role)) || typeof value !== 'string' || (value && !allowed.has(value))) throw new TypeError('Invalid DOCX mail merge field mapping');
    if (value) mappings[role] = value;
  }
  return mappings;
}

export function readWordMergeInput(sourceName: unknown, dataBase64: unknown) {
  if (typeof sourceName !== 'string' || sourceName !== posix.basename(sourceName) || /[\\\u0000-\u001f]/u.test(sourceName)
    || sourceName.length > 255 || !/\.(csv|tsv)$/iu.test(sourceName)) throw new TypeError('DOCX mail merge requires a CSV or TSV file');
  if (typeof dataBase64 !== 'string' || dataBase64.length > Math.ceil(maxWordMailMergeSourceBytes / 3) * 4
    || dataBase64.length % 4 || !/^[A-Za-z0-9+/]+={0,2}$/u.test(dataBase64)) throw new TypeError('Invalid DOCX mail merge source data');
  const bytes = Buffer.from(dataBase64, 'base64');
  return { sourceName, bytes, table: parseWordMergeTable(bytes, sourceName) };
}

export function parseWordMergeTable(bytes: Uint8Array, sourceName: string, columnDelimiter?: string): WordMergeTable {
  const limit = maxWordMailMergeSourceBytes;
  if (!bytes.length || bytes.length > limit) throw new RangeError('DOCX mail merge source must be at most 4 MiB');
  const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
    : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
  const source = new TextDecoder(encoding, { fatal: true }).decode(bytes);
  const delimiter = columnDelimiter === ',' || columnDelimiter === '\t' || columnDelimiter === ';'
    ? columnDelimiter : /\.tsv$/iu.test(sourceName) ? '\t' : ',';
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(source)) throw new Error('DOCX mail merge data contains unsupported characters');
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let quoted = false;
  let closed = false;
  const appendCell = () => {
    if (row.length >= 64 || cell.length > 32_767) throw new RangeError('DOCX mail merge data has too many columns or an oversized cell');
    row.push(cell);
    cell = '';
    closed = false;
  };
  const appendRow = () => {
    appendCell();
    if (row.some(value => value.length)) {
      if (rows.length > 10_000) throw new RangeError('DOCX mail merge contains more than 10,000 recipients');
      rows.push(row);
    }
    row = [];
  };
  for (let index = 0; index < source.length; index++) {
    const char = source[index];
    if (quoted) {
      if (char !== '"') cell += char;
      else if (source[index + 1] === '"') { cell += '"'; index++ }
      else { quoted = false; closed = true }
      continue;
    }
    if (char === delimiter) appendCell();
    else if (char === '\r' || char === '\n') {
      appendRow();
      if (char === '\r' && source[index + 1] === '\n') index++;
    } else if (char === '"' && !cell && !closed) quoted = true;
    else if (closed || char === '"') throw new Error('DOCX mail merge contains an invalid quoted value');
    else cell += char;
  }
  if (quoted) throw new Error('DOCX mail merge contains an unclosed quoted value');
  if (row.length || cell || closed) appendRow();
  const columns = rows.shift()?.map(name => name.trim()) ?? [];
  if (!rows.length || !columns.length || columns.some(name => !name || name.length > 255 || /[\t\r\n]/u.test(name))
    || new Set(columns.map(columnKey)).size !== columns.length || rows.some(row => row.length > columns.length)) {
    throw new Error('DOCX mail merge requires unique named columns and at least one well-formed recipient');
  }
  return { columns, records: rows.map(row => columns.map((_, index) => (row[index] ?? '').replace(/\r\n?/gu, '\n'))) };
}

export function parseWordMailMergeSource(pkg: WordPackage, settingsRoot: OoxmlXmlElement | undefined, settingsPart: string | undefined, merger: NativeMergeSettings | undefined): WordMailMergeSource | undefined {
  if (!merger || !settingsRoot || !settingsPart) return undefined;
  const namespace = settingsRoot.name.namespaceUri;
  const merge = firstOoxmlElement(settingsRoot, namespace, 'mailMerge');
  if (!merge) return undefined;
  const odso = firstOoxmlElement(merge, namespace, 'odso');
  const sources = [firstOoxmlElement(merge, namespace, 'dataSource'), odso && firstOoxmlElement(odso, namespace, 'src')];
  const id = sources.map(wordMergeReferenceId).find(Boolean);
  const relation = id && readWordMergeRelationship(pkg, settingsPart, id);
  if (!relation || wordMergeRelationshipRole(relation.type, namespace) !== 'data') return undefined;
  const partPath = relation.target;
  const sourceName = partPath.split(/[\\/]/u).at(-1)?.split(/[?#]/u, 1)[0] || 'Data source';
  if (relation.targetMode === 'External') return { kind: 'external', sourceName };
  if (!/\.(csv|tsv)$/iu.test(sourceName)) return { kind: 'unsupported', sourceName };
  const bytes = pkg.readBuffer(partPath);
  if (!bytes) return { kind: 'missing', sourceName };
  const col = odso && getOoxmlAttribute(firstOoxmlElement(odso, namespace, 'colDelim'), namespace, 'val');
  const delimiter = col === '9' ? '\t' : col === '44' ? ',' : col === '59' ? ';' : undefined;
  let table: WordMergeTable;
  try { table = parseWordMergeTable(bytes, sourceName, delimiter); } catch { return { kind: 'unsupported', sourceName }; }
  const mappings = defaultWordMergeMappings(table.columns);
  const native = merger.odso?.fieldMappings ?? [];
  const headerProblems: HeaderProblem[] = [];
  const olderEchoMapping = native.length === 24 && native[0]?.mappedName === 'Title';
  for (const [index, entry] of native.entries()) {
    const named = table.columns.find(column => columnKey(column) === columnKey(entry.name ?? ''));
    const positional = typeof entry.column === 'number' ? table.columns[entry.column] : undefined;
    // An explicitly attached header is never fetched on open. Compare the
    // declared field positions with the table already supplied in the package.
    if (merger.headerSource && entry.column !== undefined) {
      if (positional === undefined) headerProblems.push({field:index,column:entry.column,reason:'missing-column'});
      else if (entry.name && named !== positional) headerProblems.push({field:index,column:entry.column,reason:'different-name'});
    }
    const column = named ?? positional;
    const role = olderEchoMapping && entry.mappedName === 'Courtesy Title' ? 'Courtesy Title'
      : predefinedRole.get(matchingRoleKey(entry.mappedName ?? '')) ?? wordRecipientRoles[index] ?? entry.mappedName;
    if (!role) continue;
    if (column) mappings[role] = column;
    else if (Object.hasOwn(mappings, role)) delete mappings[role];
  }
  const parsed = { kind: 'table' as const, sourceName, partPath, ...table, mappings,
    ...(headerProblems.length ? { headerProblems } : {}) };
  if (merger.odso?.recipientProblem) {
    return { ...parsed, recipientProblem: merger.odso.recipientProblem };
  }
  const recipientRules = parseWordRecipientRules(pkg, settingsPart, odso);
  const excludedRecords = wordExcludedRecipients(table.records, recipientRules);
  return { ...parsed,
    ...(recipientRules.length ? { recipientRules, excludedRecords } : {}) };

}
