import { parseWordFieldInstruction } from './wordFieldSyntax.js';
import type { WordMailMergeSource } from './wordMailMergeSource.js';

type MergeTable = Extract<WordMailMergeSource, { kind: 'table' }>;
type Instruction = NonNullable<ReturnType<typeof parseWordFieldInstruction>>;
export type WordMergeRequest = { rows?: number[]; index?: number; sequence?: number };
type Comparator = (left: string, operator: string, right: string) => boolean | undefined;
export const wordMergeOpcodes = new Set([
  'MERGEFIELD', 'MERGEREC', 'MERGESEQ', 'NEXT', 'NEXTIF', 'SKIPIF', 'ADDRESSBLOCK', 'GREETINGLINE',
]);
export const wordMergeSwitches: Record<string, string[]> = {
  MERGEFIELD: ['b', 'f'], ADDRESSBLOCK: ['c', 'd', 'f', 'l'], GREETINGLINE: ['e', 'f', 'l'],
};
const lower = (value: string) => value.toLowerCase();
function switchValue(instruction: Instruction, name: string) {
  const value = instruction.switches.get(name)?.at(-1);
  return typeof value === 'string' ? value : undefined;
}

export function wordMailMergeRows(source: MergeTable, requested: unknown): number[] {
  const excluded = new Set(source.excludedRecords);
  if (requested === undefined) return source.records.flatMap((_, index) => excluded.has(index) ? [] : [index]);
  if (!Array.isArray(requested) || requested.length > source.records.length || new Set(requested).size !== requested.length
    || requested.some(index => !Number.isSafeInteger(index) || index < 0 || index >= source.records.length)) {
    throw new Error('Invalid DOCX mail merge recipient selection');
  }
  return requested.filter(index => !excluded.has(index));
}

export function createWordMailMergeCursor(source: WordMailMergeSource | undefined, request: WordMergeRequest | undefined, compare: Comparator) {
  if (!request || source?.kind !== 'table') return undefined;
  const selected = wordMailMergeRows(source, request.rows);
  let position = request.index ?? 0;
  const sequence = request.sequence ?? position + 1;
  if (!Number.isSafeInteger(position) || position < 0 || position >= selected.length
    || !Number.isSafeInteger(sequence) || sequence < 1) {
    throw new Error('DOCX mail merge requires a selected recipient');
  }
  let skip = false;
  const columns = new Map(source.columns.map((column, index) => [lower(column), index]));
  const byRole = new Map(Object.entries(source.mappings).map(([role, column]) => [lower(role), column]));
  const row = () => selected[position];
  const cell = (column: string | undefined): string | undefined => {
    if (column === undefined) return undefined;
    const index = columns.get(lower(column));
    if (index === undefined) return undefined;
    const record = row();
    return record === undefined ? '' : source.records[record]?.[index] ?? '';
  };
  const role = (name: string) => cell(byRole.get(lower(name))) ?? '';
  const stitched = (...roles: string[]) => roles.map(role).filter(Boolean).join(' ');
  const fullName = () => stitched('Title', 'First Name', 'Middle Name', 'Last Name', 'Suffix');

  function nameTemplate(input: string): string {
    return input.replace(/<<\s*([^<>]+?)\s*>>/gu, (_whole, name: string) => role(name) || cell(name) || '').trim();
  }

  function address(instruction: Instruction): string | undefined {
    if (instruction.args.length) return undefined;
    const culture = switchValue(instruction, 'l');
    const country = role('Country or Region');
    const nativeCountry = switchValue(instruction, 'd');
    const mode = switchValue(instruction, 'c');
    const includeCountry = mode === undefined || mode === '1' || mode === '2' && lower(nativeCountry ?? '') !== lower(country);
    if (mode !== undefined && !['0', '1', '2'].includes(mode)) return undefined;
    const format = switchValue(instruction, 'f');
    if (format && !format.includes('<<')) return undefined;
    const names = format ? nameTemplate(format) : fullName();
    const city = role('City'), state = role('State'), postal = role('Postal Code');
    const europeanPostal = /^(?:1031|1036|de(?:-|$)|fr(?:-|$))/iu.test(culture ?? '');
    const locality = europeanPostal ? [postal, city].filter(Boolean).join(' ')
      : [[city, state].filter(Boolean).join(', '), postal].filter(Boolean).join(' ');
    return [names, role('Company'), role('Address 1'), role('Address 2'), role('Address 3'), locality,
      includeCountry ? country : ''].filter(Boolean).join('\n');
  }

  function greeting(instruction: Instruction): string | undefined {
    if (instruction.args.length) return undefined;
    const name = fullName();
    const fallback = switchValue(instruction, 'e');
    if (!name) return fallback ?? 'Dear Sir or Madam,';
    const format = switchValue(instruction, 'f');
    if (format?.includes('<<')) return nameTemplate(format);
    if (format && /_TITLE_|_FIRST_|_LAST_/iu.test(format)) {
      const known: Record<string, string> = { TITLE: 'Title', FIRST: 'First Name', MIDDLE: 'Middle Name', LAST: 'Last Name', SUFFIX: 'Suffix' };
      return format.replace(/_([A-Z]+)_/giu, (_whole, key: string) => role(known[key.toUpperCase()] ?? ''))
        .replace(/[ \t]+/gu, ' ').replace(/ +(?=[,.:;])/gu, '').trim();
    }
    return format ? undefined : 'Dear ' + name + ',';
  }

  return {
    get skipped() { return skip; },
    evaluate(instruction: Instruction): string | number | undefined {
      const { command, args } = instruction;
      if (command === 'MERGEFIELD' && args.length === 1) {
        const column = args[0]!;
        const data = instruction.switches.has('m') ? cell(byRole.get(lower(column))) : cell(column) ?? cell(byRole.get(lower(column)));
        if (data === undefined) return undefined;
        if (!data) return '';
        if (instruction.switches.has('v')) return undefined;
        return (switchValue(instruction, 'b') ?? '') + data + (switchValue(instruction, 'f') ?? '');
      }
      if (command === 'MERGEREC' && !args.length) return row() === undefined ? '' : row()! + 1;
      if (command === 'MERGESEQ' && !args.length) return sequence;
      if (command === 'NEXT' && !args.length) { position++; return ''; }
      if ((command === 'NEXTIF' || command === 'SKIPIF') && args.length === 3) {
        const matched = compare(args[0]!, args[1]!, args[2]!);
        if (matched === undefined) return undefined;
        if (matched && command === 'NEXTIF') position++;
        if (matched && command === 'SKIPIF') skip = true;
        return '';
      }
      if (command === 'ADDRESSBLOCK') return address(instruction);
      if (command === 'GREETINGLINE') return greeting(instruction);
      return undefined;
    },
  };
}
