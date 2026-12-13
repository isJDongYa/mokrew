import { wordPageAt, type WordPageMap } from '@mokrew/document/docx/pagination';
import { referenceNumber } from '@mokrew/document/docx/reference-number';
import { wordTableFormula } from '@mokrew/document/docx/table-formula';
import { readWordInteractiveField } from './wordInteractiveFields.js';
import { createWordMailMergeCursor, wordMergeOpcodes, wordMergeSwitches, type WordMergeRequest } from './wordMailMergeRules.js';
import type { WordMailMergeSource } from './wordMailMergeSource.js';
import { createWordListFieldCounter, type FieldNumbering } from './wordListFields.js';
import { readWordReferenceEntry, wordReferenceFieldResult } from './wordReferenceEntries.js';
import type { WordBibliography } from './wordBibliography.js';
import { evaluateWordBibliography } from './wordBibliographyFields.js';
import { bookmarkFragments, fieldDependencies, type FieldProblem } from './ast/fieldDependencies.js';
import { parseWordFieldInstruction } from './wordFieldSyntax.js';

type FieldRecord = {
  id: string; sourcePartPath: string; paragraphId: string; ordinal: number;
  instruction: string; result: string; locked?: boolean; dirty?: boolean; sourceOrder?: number;
  boundaries?: Array<{ ordinal: number }>; hiddenByParent?: boolean;
  instructionSegments?: Array<string | { fieldId: string }>;
  legacyForm?: { type: string; defaultValue?: string | boolean; checked?: boolean; selectedIndex?: number; defaultIndex?: number; options?: string[] };
};
type Block = {
  type: string; id?: string; text?: string; styleId?: string; outlineLevel?: number;
  numberingId?: string; numberingLevel?: number; listMarker?: { fieldCounters?: number[]; text?:string; label?:string };
  runs?: Array<{ text?: string; fieldId?: string; field?: string; language?: string; noteReference?: { noteId: string; noteType: string } }>;
  rows?: Array<{ cells?: Array<{ blocks: Block[] }> }>;
};
type Bookmark = { name: string; startParagraphId: string; endParagraphId?: string; startOffset: number; endOffset?: number };
type FieldAst = {
  container: { documentPart: string; properties: { core: Record<string, unknown>; extended: Record<string, unknown>; custom: Array<{ name: string; value: unknown }> } };
  word: {
    fields: FieldRecord[]; blocks: Block[]; bookmarks: Bookmark[];
    glossary?: Array<{ name: string; blocks: Block[] }>;
    styles?: Array<{ id: string; name: string }>;
    bibliography?: WordBibliography;
    defaultLanguage?: { language?: string };
    numbering?: FieldNumbering;
    mailMergeSource?: WordMailMergeSource;
    settings?: { documentVariables?: Array<{ name: string; value: string }>; template?: { target?: string }; };
    noteNumbering?: Record<string, { restart?: string; start?: number; format?: string }>;
  };
};
type RefreshInput = {
  fieldIds?: string[];
  changedParagraphIds?: string[];
  filePath?: string;
  sourceByteLength?: number;
  userProfile?: unknown;
  mailMerge?: WordMergeRequest;
  now?: string;
  locale?: string;
  timeZone?: string;
  pagination?: WordPageMap;
};
type Instruction = NonNullable<ReturnType<typeof parseWordFieldInstruction>>;
type FieldValue = string | number | boolean | Date;
type FieldWrite = { paragraphId: string; ordinal: number; instruction: string; result: string; dirty: false };
const valueSwitches: Record<string, string[]> = {
  ...wordMergeSwitches,
  HYPERLINK: ['l', 'o', 't'], SEQ: ['r', 's'], LISTNUM: ['l', 's'], SYMBOL: ['f', 's'], STYLEREF: [], NOTEREF: [],
};
const metadataFields: Record<string, [string, string]> = {
  AUTHOR: ['core', 'creator'], COMMENTS: ['core', 'description'], CREATEDATE: ['core', 'created'],
  EDITTIME: ['extended', 'TotalTime'], KEYWORDS: ['core', 'keywords'], LASTSAVEDBY: ['core', 'lastModifiedBy'],
  PRINTDATE: ['core', 'lastPrinted'], REVNUM: ['core', 'revision'], SAVEDATE: ['core', 'modified'],
  SUBJECT: ['core', 'subject'], TITLE: ['core', 'title'],
};
const namedProperties: Record<string, [string, string]> = {
  author: metadataFields.AUTHOR!, comments: metadataFields.COMMENTS!, createtime: metadataFields.CREATEDATE!,
  category: ['core', 'category'], company: ['extended', 'Company'], edittime: metadataFields.EDITTIME!,
  keywords: metadataFields.KEYWORDS!, lastauthor: metadataFields.LASTSAVEDBY!, lastsavetime: metadataFields.SAVEDATE!,
  manager: ['extended', 'Manager'], revisionnumber: metadataFields.REVNUM!, subject: metadataFields.SUBJECT!,
  title: metadataFields.TITLE!,
};
const dateCommands = new Set(['CREATEDATE', 'PRINTDATE', 'SAVEDATE', 'DATE', 'TIME']);
const sectionFields = new Set(['SECTION', 'SECTIONPAGES']);
const userFieldNames = { USERNAME: 'name', USERINITIALS: 'initials', USERADDRESS: 'address' } as const;

function paragraphs(blocks: Block[]): Block[] {
  return blocks.flatMap(block => block.type === 'table'
    ? (block.rows ?? []).flatMap(row => (row.cells ?? []).flatMap(cell => paragraphs(cell.blocks)))
    : block.type === 'paragraph' ? [block] : []);
}

function switchValue(field: Instruction, key: string): string | undefined {
  const value = field.switches.get(key)?.at(-1);
  return typeof value === 'string' ? value : undefined;
}
const keyOf = (value: string) => value.toLowerCase();

export function evaluateWordReferenceField(ast: FieldAst, instruction: string, options: RefreshInput = {}) {
  return wordReferenceFieldResult(instruction, {
    fields: ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart),
    bookmarks: ast.word.bookmarks,
    paragraphs: paragraphs(ast.word.blocks),
    styles: ast.word.styles,
    pages: options.pagination?.paragraphs ?? {},
    fieldPages: options.pagination?.fields,
    locale: options.locale,
  });
}

export function evaluateWordFieldResults(ast: FieldAst, options: RefreshInput): { writes: FieldWrite[]; unresolved: string[]; problems: Map<string, FieldProblem>; skipped?: boolean } {
  const bodyFields = ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart);
  const requested = options.fieldIds;
  if (requested !== undefined && (!Array.isArray(requested) || requested.length === 0 || requested.length > 10_000
    || new Set(requested).size !== requested.length || requested.some(id => typeof id !== 'string'))) {
    throw new Error('DOCX field refresh requires a valid field selection');
  }
  const byId = new Map(bodyFields.map(field => [field.id, field]));
  if (requested?.some(id => !byId.has(id))) throw new Error('DOCX field refresh selection is no longer available');
  let chosen = requested && new Set(requested);
  const blocks = paragraphs(ast.word.blocks);
  const positions = new Map(blocks.map((block, index) => [block.id, index]));
  const bookmarks = new Map(ast.word.bookmarks.map(bookmark => [keyOf(bookmark.name), bookmark]));
  const sorted = [...bodyFields].sort((a,b) =>
    (positions.get(a.paragraphId) ?? 0) - (positions.get(b.paragraphId) ?? 0)
      || (a.sourceOrder ?? a.ordinal) - (b.sourceOrder ?? b.ordinal));
  const dependencies = fieldDependencies({ ...ast.word, fields: sorted });
  const problems = new Map<string, FieldProblem>();
  if (options.changedParagraphIds !== undefined) {
    const changed = options.changedParagraphIds;
    if (requested || !Array.isArray(changed) || !changed.length || changed.length>10_000 ||
        changed.some(id=>typeof id!=='string' || !positions.has(id))) {
      throw new Error('DOCX field refresh requires current source paragraphs or an explicit field selection');
    }
    const affected = new Set(changed);
    const affectedMarks = new Set<string>();
    for (const [name,mark] of bookmarks) {
      const start=positions.get(mark.startParagraphId), end=positions.get(mark.endParagraphId ?? mark.startParagraphId);
      if (start!==undefined && end!==undefined && changed.some(id=>positions.get(id)!>=start && positions.get(id)!<=end))
        affectedMarks.add(name);
    }
    const heading = blocks.some(p=>p.id && affected.has(p.id) && (p.outlineLevel!==undefined || p.styleId));
    chosen = new Set<string>();
    for (const id of dependencies.order) {
      const {sources,inputs}=dependencies.nodes.get(id)!;
      if (inputs.some(upstream=>chosen!.has(upstream)) || sources.some(source=>
        source.type==='bookmark' && affectedMarks.has(source.key) || source.type==='headings' && heading ||
        source.type==='pagination' && !!options.pagination || source.type==='numbering')) chosen.add(id);
    }
  }
  const variables = new Map(ast.word.settings?.documentVariables?.map(item => [keyOf(item.name), item.value]));
  const properties = ast.container.properties;
  const profile = fieldUserProfile(options.userProfile);
  const mailMerge = createWordMailMergeCursor(ast.word.mailMergeSource, options.mailMerge, compareFieldOperands);
  const nextListFieldValue = createWordListFieldCounter(ast.word.numbering, blocks);
  const custom = new Map(properties.custom.map(item => [keyOf(item.name), item.value]));
  const sequences = new Map<string, { count: number; heading?: Block }>();
  const assigned = new Map<string, string>();
  const results = new Map<string, string>();
  const writes: FieldWrite[] = [];
  const unresolved: string[] = [];
  const now = options.now === undefined ? new Date() : new Date(options.now);
  if (typeof options.now !== 'string' && options.now !== undefined || !Number.isFinite(now.valueOf())) throw new Error('Invalid field date');
  let locale = 'en-US';
  if (options.locale !== undefined) locale = Intl.getCanonicalLocales(options.locale)[0] ?? locale;
  else locale = supportedFieldLanguage(ast.word.defaultLanguage?.language) ?? locale;

  function bookmarkText(bookmark: Bookmark): string | undefined {
    const start = positions.get(bookmark.startParagraphId), end = positions.get(bookmark.endParagraphId ?? '');
    if (start === undefined || end === undefined || start > end || bookmark.endOffset === undefined) return undefined;
    return blocks.slice(start, end + 1).map((block, index) => bookmarkFragments(block,
      index === 0 ? bookmark.startOffset : 0, start + index === end ? bookmark.endOffset : undefined,
    ).map(part => {
      const field = part.fieldId && byId.get(part.fieldId);
      // A selective refresh must see the value that will actually be
      // published. In particular a manually overridden SEQ outside the
      // requested set must not be replaced by its hypothetical counter.
      return part.whole && field && (!chosen || chosen.has(field.id)) && part.text === field.result
        ? results.get(field.id) ?? part.text : part.text;
    }).join('')).join('\n');
  }

  function readProperty(location: [string, string] | undefined): FieldValue | undefined {
    if (!location) return undefined;
    const [part, name] = location;
    const values = part === 'core' ? properties.core : properties.extended;
    const value = values[name];
    return scalar(value);
  }

  function referenceNote(bookmark: Bookmark): string | undefined {
    const block = blocks[positions.get(bookmark.startParagraphId) ?? -1];
    let offset = 0;
    const target = block?.runs?.find(run => {
      if (run.noteReference && offset >= bookmark.startOffset && (bookmark.endOffset === undefined || offset <= bookmark.endOffset)) return true;
      offset += run.text?.length ?? 0;
      return false;
    })?.noteReference;
    if (!target) return undefined;
    const numbering = ast.word.noteNumbering?.[target.noteType];
    if (numbering?.restart && numbering.restart !== 'continuous') return undefined;
    const labels = new Set<string>();
    for (const block of blocks) for (const { noteReference } of block.runs ?? []) {
      if (noteReference?.noteType !== target.noteType) continue;
      labels.add(noteReference.noteId);
      if (noteReference.noteId === target.noteId) return String((numbering?.start ?? 1) + labels.size - 1);
    }
    return undefined;
  }

  function evaluate(field: FieldRecord, instruction: Instruction, source: string): FieldValue | undefined {
    const { command, args, switches } = instruction;
    const first = args[0], name = first?.toLowerCase();
    const location = positions.get(field.paragraphId);
    const page = options.pagination?.fields?.[field.id] ?? options.pagination?.paragraphs?.[field.paragraphId];
    if (Object.hasOwn(metadataFields, command)) {
      const source = readProperty(metadataFields[command]);
      return dateCommands.has(command) ? toDate(source) : source;
    }
    if (command === 'DATE' || command === 'TIME') return now;
    if (wordMergeOpcodes.has(command)) return mailMerge?.evaluate(instruction);
    if (args.length === 0 && Object.hasOwn(userFieldNames, command)) return profile[userFieldNames[command as keyof typeof userFieldNames]];
    if (command === 'CITATION' || command === 'BIBLIOGRAPHY') return evaluateWordBibliography(ast.word.bibliography, source);
    if (command === 'XE' || command === 'TA' || command === 'TC') return readWordReferenceEntry(source) ? '' : undefined;
    if (command === 'INDEX' || command === 'TOA' || command === 'TOC') return evaluateWordReferenceField(ast, source, options);
    if (command === 'DOCPROPERTY' && name) {
      if (custom.has(name)) return scalar(custom.get(name));
      return Object.hasOwn(namedProperties, name) ? readProperty(namedProperties[name]) : undefined;
    }
    if (command === 'DOCVARIABLE' && name) return variables.get(name);
    if (command === 'FILENAME' && options.filePath) {
      return switches.has('p') && /[\\/]/u.test(options.filePath) ? options.filePath
        : switches.has('p') ? undefined : options.filePath.split(/[\\/]/u).at(-1);
    }
    if (command === 'TEMPLATE') {
      const target = ast.word.settings?.template?.target ?? scalar(properties.extended.Template);
      if (typeof target !== 'string') return undefined;
      return switches.has('p') ? target : target.split(/[\\/]/u).at(-1);
    }
    if (command === 'AUTOTEXT' && name) return ast.word.glossary?.find(item => keyOf(item.name) === name)?.blocks.map(block => block.text ?? '').join('\n');
    if (command === 'ASK') {
      const ask = readWordInteractiveField(source);
      if (ask?.kind !== 'ask' || !ask.bookmark) return undefined;
      assigned.set(keyOf(ask.bookmark), field.result);
      return field.result;
    }
    if (command === 'FILLIN') return field.result;
    if (command === 'AUTOTEXTLIST') {
      const list = readWordInteractiveField(source);
      return list?.kind === 'autoTextList' ? field.result || list.literal : undefined;
    }
    if (command === 'HYPERLINK') return undefined;
    if (command === 'MACROBUTTON') return args.length > 1 ? args.slice(1).join(' ') : undefined;
    if (command === 'FILESIZE' && args.length === 0) {
      const size = options.sourceByteLength;
      if (typeof size !== 'number' || !Number.isSafeInteger(size) || size < 0 || switches.has('k') && switches.has('m')) return undefined;
      const divisor = switches.has('m') ? 1024 ** 2 : switches.has('k') ? 1024 : 1;
      return Math.round(size / divisor);
    }
    if (command === 'LISTNUM' && !field.hiddenByParent) return nextListFieldValue(instruction, location);
    if (command === 'GOTOBUTTON' && name && bookmarks.has(name) && args.length > 1) return args.slice(1).join(' ');
    if (command === 'NUMPAGES') return Number.isSafeInteger(options.pagination?.count) && options.pagination!.count > 0 ? options.pagination!.count : undefined;
    if (command === 'PAGE') return page?.label;
    if (sectionFields.has(command)) {
      const value = command === 'SECTION' ? page?.section : page?.sectionPages;
      return Number.isSafeInteger(value) && value! > 0 ? value : undefined;
    }
    if (command === 'PAGEREF' && name) {
      const anchor = bookmarks.get(name);
      return !switches.has('p') && anchor ? wordPageAt(options.pagination, anchor.startParagraphId, anchor.startOffset)?.label : undefined;
    }
    if (command === 'REF' && name) {
      const bookmark = bookmarks.get(name);
      const position = bookmark && positions.get(bookmark.startParagraphId);
      if (switches.has('p') && position !== undefined && location !== undefined) {
        const chinese = /^zh/iu.test(locale) || (!options.locale && /^(上方|下方)$/u.test(field.result));
        return position < location ? (chinese ? '上方' : 'above') : (chinese ? '下方' : 'below');
      }
      const numbering = (['n','r','w'] as const).find(key => switches.has(key));
      if (numbering && position !== undefined) {
        return referenceNumber(blocks[position], location === undefined ? undefined : blocks[location], numbering);
      }
      return assigned.get(name) ?? (bookmark && bookmarkText(bookmark));
    }
    if (command === 'NOTEREF' && name && !switches.has('p')) {
      const bookmark = bookmarks.get(name);
      return bookmark && referenceNote(bookmark);
    }
    if (command === 'SET' && name && args.length === 2) {
      assigned.set(name, args[1]!);
      return '';
    }
    if (command === 'SEQ' && name && location !== undefined) {
      if (switches.has('n') && switches.has('c')) return undefined;
      const level = switchValue(instruction, 's');
      const heading = level === undefined ? undefined : blocks.slice(0, location + 1).findLast(block => block.outlineLevel === Number(level) - 1);
      const prior = sequences.get(name);
      const current = prior?.heading === heading ? prior?.count ?? 0 : 0;
      const reset = switchValue(instruction, 'r');
      const next = reset === undefined ? switches.has('c') ? current : current + 1 : Number(reset);
      if (!Number.isSafeInteger(next)) return undefined;
      sequences.set(name, { count: next, ...(heading ? { heading } : {}) });
      return switches.has('h') && !switches.has('*') ? '' : next;
    }
    if (command === 'STYLEREF' && name && location !== undefined && switches.size === 0) {
      const style = ast.word.styles?.find(item => keyOf(item.id) === name || keyOf(item.name) === name)?.id ?? first;
      return (blocks.slice(0, location).findLast(block => block.styleId === style)
        ?? blocks.slice(location + 1).find(block => block.styleId === style))?.text;
    }
    if (command === 'COMPARE' && args.length === 3 || command === 'IF' && args.length === 5) {
      const matched = compareFieldOperands(args[0]!, args[1]!, args[2]!);
      if (matched === undefined) return undefined;
      return command === 'COMPARE' ? matched ? 1 : 0 : args[matched ? 3 : 4];
    }
    if (command === 'QUOTE') return args.length ? args.join('') : undefined;
    if (command === 'SYMBOL' && first && !switches.has('a') && !switches.has('j') && !switches.has('f')) {
      const code = /^0[xX][\da-f]+$/iu.test(first) ? Number(first) : /^\d+$/u.test(first) ? Number(first) : NaN;
      if (Number.isInteger(code) && code >= 32 && code <= 0x10ffff && (code < 0xd800 || code > 0xdfff)) return String.fromCodePoint(code);
    }
    if (command === 'FORMTEXT' && field.legacyForm?.type === 'text') return field.result || scalar(field.legacyForm.defaultValue);
    if (command === 'FORMCHECKBOX' && field.legacyForm?.type === 'checkbox') {
      return field.legacyForm.checked ?? field.legacyForm.defaultValue ? '☒' : '☐';
    }
    if (command === 'FORMDROPDOWN' && field.legacyForm?.type === 'dropdown') {
      return field.legacyForm.options?.[field.legacyForm.selectedIndex ?? field.legacyForm.defaultIndex ?? 0];
    }
    if (command === 'NUMWORDS' || command === 'NUMCHARS') {
      const authored = properties.extended[command === 'NUMWORDS' ? 'Words' : 'Characters'];
      if (typeof authored === 'number' && Number.isSafeInteger(authored) && authored >= 0) return authored;
      const source = blocks.map(block => block.runs?.filter(run => !run.field).map(run => run.text ?? '').join('') ?? block.text ?? '').join('\n');
      if (command === 'NUMCHARS') return Array.from(source.replace(/\s/gu, '')).length;
      return Array.from(new Intl.Segmenter(locale, { granularity: 'word' }).segment(source)).filter(word => word.isWordLike).length;
    }
    return undefined;
  }

  for (const id of dependencies.order) {
    const field = byId.get(id)!;
    const problem = dependencies.nodes.get(id)?.problem;
    if (problem) {
      results.set(id,field.result);
      if ((!chosen || chosen.has(id)) && !field.locked) {
        unresolved.push(id);
        problems.set(id,problem);
      }
      continue;
    }
    const source = field.instructionSegments?.map(part =>
      typeof part === 'string' ? part : JSON.stringify(results.get(part.fieldId) ?? byId.get(part.fieldId)?.result ?? ''),
    ).join('') ?? field.instruction;
    const keyword = source.trim().split(/\s/u, 1)[0]?.toUpperCase() ?? '';
    const instruction = parseWordFieldInstruction(source, valueSwitches[keyword]);
    const original = field.result;
    const selected = (!chosen || chosen.has(field.id)) && !field.locked;
    const evaluated = instruction && (!field.locked || keyword === 'SET' || keyword === 'SEQ' || keyword === 'LISTNUM' || keyword === 'ASK') ? evaluate(field, instruction, source) : undefined;
    const currentBlock = blocks[positions.get(field.paragraphId) ?? -1];
    const fieldLanguage = options.locale !== undefined ? locale : supportedFieldLanguage(currentBlock?.runs?.find(run => run.fieldId === field.id)?.language) ?? locale;
    const result = source.trimStart().startsWith('=') ? wordTableFormula(ast.word.blocks, field.paragraphId, source)
      : instruction && evaluated !== undefined ? formatWordFieldResult(evaluated, instruction, fieldLanguage, options.timeZone) : undefined;
    results.set(field.id, field.locked ? original : result ?? original);
    if (!selected || field.hiddenByParent && !chosen?.has(field.id)) continue;
    if (result === undefined) unresolved.push(field.id);
    else if ((result !== original || field.dirty) && result.length <= 100_000) {
      writes.push({ paragraphId: field.paragraphId, ordinal: field.ordinal, instruction: field.instruction, result, dirty: false });
    }
  }
  return { writes, unresolved, problems, ...(mailMerge ? { skipped: mailMerge.skipped } : {}) };
}

function fieldUserProfile(input: unknown): { name?: string; initials?: string; address?: string } {
  if (input === undefined) return {};
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('Invalid DOCX field user profile');
  const values = input as Record<string, unknown>;
  const clean = (key: string, limit: number, controls: RegExp) => {
    const raw = values[key];
    if (raw === undefined) return undefined;
    if (typeof raw !== 'string') throw new TypeError('Invalid DOCX field user information');
    const value = raw.replace(/\r\n?/gu, '\n').trim();
    if (value.length > limit || controls.test(value)) throw new TypeError('Invalid DOCX field user information');
    return value || undefined;
  };
  return {
    name: clean('name', 256, /[\u0000-\u001f]/u),
    initials: clean('initials', 32, /[\u0000-\u001f]/u),
    address: clean('address', 4096, /[\u0000-\u0008\u000b-\u001f]/u),
  };
}

function supportedFieldLanguage(value: string | undefined): string | undefined {
  if (!value || value === 'x-none') return undefined;
  try { return Intl.getCanonicalLocales(value)[0]; } catch { return undefined; }
}

function scalar(value: unknown): string | number | boolean | undefined {
  return typeof value === 'string' || typeof value === 'boolean' || typeof value === 'number' && Number.isFinite(value) ? value : undefined;
}

function toDate(value: FieldValue | undefined): Date | undefined {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}/u.test(value)) return undefined;
  const date = new Date(value);
  return Number.isFinite(date.valueOf()) ? date : undefined;
}

function compareFieldOperands(left: string, operator: string, right: string): boolean | undefined {
  const numeric = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)$/u;
  const order = numeric.test(left) && numeric.test(right)
    ? Math.sign(Number(left) - Number(right)) : left < right ? -1 : left > right ? 1 : 0;
  switch (operator) {
    case '=': return order === 0;
    case '<>': return order !== 0;
    case '<': return order < 0;
    case '>': return order > 0;
    case '<=': return order <= 0;
    case '>=': return order >= 0;
    default: return undefined;
  }
}

function formatWordFieldResult(value: FieldValue, field: Instruction, locale: string, timeZone?: string): string | undefined {
  const dateMask = switchValue(field, '@');
  const numericMask = switchValue(field, '#');
  let result: string;
  const date = value instanceof Date ? value : dateMask ? toDate(value) : undefined;
  if (date) {
    if (numericMask) return undefined;
    const zone = field.command === 'DATE' || field.command === 'TIME' ? timeZone ?? 'UTC' : 'UTC';
    result = formatWordDate(date, dateMask ?? (field.command === 'TIME' ? 'h:mm AM/PM' : 'M/d/yyyy'), locale, zone);
  } else if (numericMask) {
    if (typeof value === 'boolean' || !/^[0#][0#,]*(?:\.[0#]+)?$/u.test(numericMask)) return undefined;
    const number = Number(value);
    const [integer = '', decimals = ''] = numericMask.split('.');
    const digits = Math.max(1, integer.replace(/[^0]/gu, '').length);
    if (!Number.isFinite(number) || decimals.length > 20 || integer.length > 30 || digits > 21) return undefined;
    result = new Intl.NumberFormat(locale, { useGrouping: integer.includes(','), minimumIntegerDigits: digits,
      minimumFractionDigits: decimals.replace(/[^0]/gu, '').length, maximumFractionDigits: decimals.length }).format(number);
  } else result = typeof value === 'boolean' ? value ? 'True' : 'False' : String(value);
  for (const format of field.switches.get('*') ?? []) {
    if (typeof format !== 'string') return undefined;
    switch (format.toLowerCase()) {
      case 'mergeformat': case 'charformat': case 'arabic': break;
      case 'upper': result = result.toLocaleUpperCase(locale); break;
      case 'lower': result = result.toLocaleLowerCase(locale); break;
      case 'firstcap': result = result.replace(/\p{L}/u, letter => letter.toLocaleUpperCase(locale)); break;
      case 'caps': result = result.replace(/(^|\s)(\p{L})/gu, (_, space: string, letter: string) => space + letter.toLocaleUpperCase(locale)); break;
      case 'roman': case 'alphabetic': {
        const number = Number(result);
        const candidate = format.toLowerCase() === 'roman' ? romanNumber(number) : alphabeticNumber(number);
        if (candidate === undefined) return undefined;
        result = /^[A-Z]/u.test(format) ? candidate : candidate.toLowerCase();
        break;
      }
      default: return undefined;
    }
  }
  return result;
}

function romanNumber(number: number): string | undefined {
  if (!Number.isInteger(number) || number < 1 || number >= 4000) return undefined;
  let value = number, text = '';
  for (const [size, letter] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'],
    [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
    const count = Math.trunc(value / size);
    text += letter.repeat(count);
    value %= size;
  }
  return text;
}

function alphabeticNumber(number: number): string | undefined {
  if (!Number.isSafeInteger(number) || number < 1) return undefined;
  let value = number, text = '';
  while (value > 0) {
    value--;
    text = String.fromCharCode(65 + value % 26) + text;
    value = Math.trunc(value / 26);
  }
  return text;
}

export function formatWordDate(date: Date, mask: string, locale: string, timeZone: string): string {
  const parsed = Object.fromEntries(new Intl.DateTimeFormat('en-US', { timeZone, year: 'numeric', month: 'numeric', day: 'numeric',
    hour: 'numeric', minute: 'numeric', second: 'numeric', hourCycle: 'h23' }).formatToParts(date).map(part => [part.type, Number(part.value)]));
  const year = parsed.year!, month = parsed.month!, day = parsed.day!, hour = parsed.hour!, minute = parsed.minute!, second = parsed.second!;
  const symbols: Record<string, number> = {
    yyyy: year, yy: year % 100, M: month, MM: month,
    d: day, dd: day, H: hour, HH: hour,
    h: hour % 12 || 12, hh: hour % 12 || 12,
    m: minute, mm: minute, s: second, ss: second,
  };
  return mask.replace(/'(?:[^']|'')*'|AM\/PM|am\/pm|yyyy|yy|MMMM|MMM|MM?|dddd|ddd|dd?|HH?|hh?|mm?|ss?/gu, token => {
    if (token.startsWith("'")) return token.slice(1, -1).replace(/''/gu, "'");
    if (token.toUpperCase() === 'AM/PM') {
      const label = hour < 12 ? 'AM' : 'PM';
      return token === token.toUpperCase() ? label : label.toLowerCase();
    }
    if (token === 'MMM' || token === 'MMMM') return new Intl.DateTimeFormat(locale, { timeZone, month: token.length === 3 ? 'short' : 'long' }).format(date);
    if (token === 'ddd' || token === 'dddd') return new Intl.DateTimeFormat(locale, { timeZone, weekday: token.length === 3 ? 'short' : 'long' }).format(date);
    return String(symbols[token]).padStart(token.length, '0');
  });
}
