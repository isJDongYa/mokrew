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
import { itemAt } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';
import { localFieldSource } from './wordLinkedFields.js';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';
import { readWordMergeInput } from './wordMailMergeSource.js';
import { wordFieldText, wordFieldValue, type WordFieldElement } from './wordFieldNodes.js';

type Node = WordFieldElement['children'][number];
type TableGroup = { start: WordFieldElement; end: WordFieldElement; table?: WordFieldElement; flag: WordFieldElement;
  instruction: string; locked: boolean };
const wml = new Set<string>([OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml]);
const simpleSwitches = new Set(['d', 's', 'h', 'f', 't']);

function typedElement(node: Node | undefined, names: readonly string[]): node is WordFieldElement {
  return Boolean(node?.kind === 'element' && 'name' in node && wml.has(node.name.namespaceUri) && names.includes(node.name.localName));
}

function fieldNodes(paragraph: WordFieldElement) {
  return paragraph.children.filter(node => typedElement(node, ['r'])).flatMap(run => (run as WordFieldElement).children)
    .filter(node => typedElement(node, ['fldChar', 'instrText'])) as WordFieldElement[];
}

export function scanWordDatabaseFields(body: WordFieldElement): TableGroup[] {
  const found: TableGroup[] = [];
  for (const [index, start] of body.children.entries()) {
    if (!typedElement(start, ['p'])) continue;
    const nodes = fieldNodes(start);
    const flag = nodes[0];
    if (!flag || wordFieldValue(flag, 'fldCharType') !== 'begin') continue;
    const final = nodes.at(-1);
    if (!final || wordFieldValue(final, 'fldCharType') !== 'separate') continue;
    if (!nodes.slice(1, -1).every(node => typedElement(node, ['instrText']))) continue;
    const instruction = nodes.slice(1, -1).map(wordFieldText).join('').trim();
    if (!/^DATABASE(?:\s|$)/iu.test(instruction)) continue;
    const next = body.children[index + 1];
    const table = typedElement(next, ['tbl']) ? next : undefined;
    const end = table ? body.children[index + 2] : next;
    if (!typedElement(end, ['p'])) continue;
    const endNodes = fieldNodes(end);
    if (endNodes.length !== 1 || wordFieldValue(itemAt(endNodes, 0), 'fldCharType') !== 'end') continue;
    const locked = /^(?:1|on|true)$/iu.test(wordFieldValue(flag, 'fldLock') ?? '');
    found.push({ start, end, table, flag, instruction, locked });
  }
  return found;
}

export function readWordDatabaseInstruction(instruction: string) {
  const code = parseWordFieldInstruction(instruction, ['d', 's', 'f', 't', 'c', 'b', 'l']);
  if (code?.command !== 'DATABASE' || code.args.length || [...code.switches.keys()].some(key => !simpleSwitches.has(key))) return undefined;
  const flag = (key: string) => code.switches.get(key)?.[0];
  const source = flag('d');
  const query = flag('s');
  if (typeof source !== 'string' || typeof query !== 'string' || source.length > 1024 || query.length > 2048
    || /[\x00-\x1f]/u.test(source) || !localFieldSource(source)) return undefined;
  const name = source.split(/[\\/]/u).at(-1);
  if (!name || !/\.(?:csv|tsv)$/iu.test(name)) return undefined;
  const first = flag('f') === undefined ? 1 : Number(flag('f'));
  const last = flag('t') === undefined ? Number.MAX_SAFE_INTEGER : Number(flag('t'));
  if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first < 1 || last < first) return undefined;
  return { name, source, query, first, last, header: flag('h') === true };
}

const identifier = /(?:\[(?:[^\]\\\x00-\x1f]|\]\])+\]|[A-Za-z_][A-Za-z0-9_.-]*)/u.source;
const literal = /(?:'(?:[^']|'')*'|[+-]?(?:\d+(?:\.\d*)?|\.\d+))/u.source;
const selection = /(?:\*|IDENTIFIER(?:\s*,\s*IDENTIFIER)*)/u.source.replaceAll('IDENTIFIER', identifier);
const queryPattern = new RegExp(
  (/^SELECT\s+(?<projection>PROJECTION)\s+FROM\s+(?<table>IDENTIFIER)/u.source
   + /(?:\s+WHERE\s+(?<condition>IDENTIFIER)\s*(?<operator><>|!=|<=|>=|=|<|>)\s*(?<operand>LITERAL))?/u.source
   + /(?:\s+ORDER\s+BY\s+(?<order>IDENTIFIER)(?:\s+(?<direction>ASC|DESC))?)?\s*;?$/u.source)
    .replaceAll('IDENTIFIER', identifier).replace('PROJECTION', selection).replace('LITERAL', literal),
  'iu',
);

function sqlName(raw: string): string {
  return raw.startsWith('[') ? raw.slice(1, -1).replace(/\]\]/gu, ']') : raw;
}

function orderDatabaseCells(a: string, b: string): number {
  if (a.trim() && b.trim() && Number.isFinite(Number(a)) && Number.isFinite(Number(b))) return Number(a) - Number(b);
  return a < b ? -1 : a > b ? 1 : 0;
}

function satisfies(order: number, operator: string): boolean {
  if (operator === '=') return order === 0;
  if (operator === '<>' || operator === '!=') return order !== 0;
  if (operator === '<') return order < 0;
  if (operator === '<=') return order <= 0;
  if (operator === '>') return order > 0;
  return order >= 0;
}

export function refreshWordDatabaseValues(code: NonNullable<ReturnType<typeof readWordDatabaseInstruction>>, name: unknown, data: unknown) {
  if (typeof name !== 'string' || name.normalize('NFC').toLowerCase() !== code.name.normalize('NFC').toLowerCase()) {
    throw new Error('Choose the local source named by the DOCX DATABASE field');
  }
  const { table } = readWordMergeInput(name, data);
  const parsed = queryPattern.exec(code.query.trim())?.groups;
  if (!parsed?.table || !parsed.projection) throw new Error('Use a read-only SELECT query with optional WHERE and ORDER BY for this DOCX DATABASE field');
  const source = sqlName(parsed.table).toLowerCase();
  const normalized = code.name.toLowerCase();
  if (source !== normalized && source !== normalized.replace(/\.[^.]+$/u, '')) {
    throw new Error('The DOCX DATABASE SELECT must refer to the chosen file');
  }
  const columns = new Map(table.columns.map((entry, index) => [entry.toLowerCase(), index]));
  function column(value: string) {
    const index = columns.get(sqlName(value).toLowerCase());
    if (index === undefined) throw new Error('The DOCX DATABASE query refers to an unknown column');
    return index;
  }
  const listed = parsed.projection;
  const selected = listed === '*' ? table.columns.map((_, index) => index)
    : [...listed.matchAll(new RegExp(identifier, 'gu'))].map(match => column(match[0]));
  if (!selected.length || selected.length > 61 || new Set(selected).size !== selected.length) throw new Error('Choose up to 61 unique Word table columns');
  let rows = table.records;
  if (parsed.condition && parsed.operand && parsed.operator) {
    const at = column(parsed.condition);
    const operand = parsed.operand;
    const quoted = operand.startsWith("'");
    const value = quoted ? operand.slice(1, -1).replace(/''/gu, "'") : operand;
    const operator = parsed.operator;
    rows = rows.filter(row => {
      const cell = row[at] ?? '';
      const order = quoted ? (cell < value ? -1 : cell > value ? 1 : 0) : orderDatabaseCells(cell, value);
      return satisfies(order, operator);
    });
  }
  if (parsed.order) {
    const at = column(parsed.order);
    const descending = parsed.direction?.toUpperCase() === 'DESC' ? -1 : 1;
    rows = rows.toSorted((a, b) => orderDatabaseCells(a[at] ?? '', b[at] ?? '') * descending);
  }
  const result = rows.slice(code.first - 1, code.last).map(row => selected.map(index => row[index] ?? ''));
  if (code.header) result.unshift(selected.map(index => itemAt(table.columns, index)));
  if (!result.length || result.length > 500 || result.length * selected.length > 8000) {
    throw new Error('A DOCX DATABASE result requires between 1 and 500 rows and at most 8,000 cells');
  }
  return result;
}
