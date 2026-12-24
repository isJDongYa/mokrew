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
import { hasKey, optionalField, isObject, isList, itemAt } from '@mokrew/contracts/field-values';
import { wordSymbolField } from './wordIntrinsicFields.js';
import { metadataFields, namedProperties } from './wordPropertyFields.js';
import { wordStatistics } from '@mokrew/docx-shared/word-statistics';
import { pageNumberText, wordFootnoteCounter } from '@mokrew/docx-shared/note-numbering';
import { wordPageAt, type WordPageMap } from '@mokrew/docx-shared/pagination';
import { referenceNumber } from '@mokrew/docx-shared/reference-number';
import { evaluateWordFormula, wordNumberPicture, wordResultSwitch } from '@mokrew/docx-shared/table-formula';
import { readWordInteractiveField } from './wordInteractiveFields.js';
import { createWordMailMergeCursor, wordMergeOpcodes, wordMergeSwitches, type WordMergeRequest } from './wordMailMergeRules.js';
import type { WordMailMergeSource } from './wordMailMergeSource.js';
import { createWordListFieldCounter, type FieldNumbering } from './wordListFields.js';
import { matchWordIndexRows, type WordIndexPatch } from './wordIndexCache.js';
import { readWordReferenceEntry, wordReferenceFieldResult, type WordIndexRow } from '@mokrew/docx-shared/reference-entries';
import type { WordBibliography } from './wordBibliography.js';
import { evaluateWordBibliography } from './wordBibliographyFields.js';
import { bookmarkFragments, fieldDependencies, type FieldProblem } from './ast/fieldDependencies.js';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';

type FieldRecord = {
  id: string; sourcePartPath: string; paragraphId: string; ordinal: number;
  instruction: string; result: string; locked?: boolean; dirty?: boolean; sourceOrder?: number;
  boundaries?: Array<{ ordinal: number; kind?:string }>; hiddenByParent?: boolean;
  representation?:string; intrinsic?:{text:string}; indexRows?:string[][];
  instructionSegments?: Array<string | { fieldId: string }>;
  legacyForm?: { type: string; enabled?: boolean; inputType?: string; maxLength?: number; defaultValue?: string | boolean; checked?: boolean; selectedIndex?: number; defaultIndex?: number; options?: (string|undefined)[] };
};
export function validFormText(input: {inputType?: string; maxLength?: number}, value: string) {
  if (input.maxLength && [...value].length > input.maxLength) return false;
  switch (input.inputType ?? 'regular') {
    case 'regular': return true;
    case 'number': return /^[+-]?(?:\d+(?:[.,]\d+)?|[.,]\d+)$/u.test(value.trim());
    case 'date': {
      const match = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/u.exec(value.trim());
      if (!match) return false;
      const y = Number(match[1]), m = Number(match[2]), d = Number(match[3]);
      const date = new Date(Date.UTC(y, m - 1, d));
      return date.getUTCFullYear() === y && date.getUTCMonth() === m - 1 && date.getUTCDate() === d;
    }
    default: return false;
  }
}

type Block = {
  type: string; id?: string; text?: string; styleId?: string; outlineLevel?: number;
  numberingId?: string; numberingLevel?: number; listMarker?: { fieldCounters?: (number|undefined)[]; kind?:string; text?:string; label?:string };
  runs?: Array<{ text?: string; fieldId?: string; field?: string; language?: string; noteReference?: { noteId: string; noteType: string; customMark?: string; brackets?: boolean } }>;
  rows?: readonly { cells?: readonly { blocks: readonly Block[] }[] }[];
};
import { bookmarkContains, type Bookmark } from './ast/bookmarkRange.js';
type NoteNumbering = Record<string, { restart?: string; start?: number; format?: string }>;
type NoteSection = { endBlockIndex: number; noteNumbering?: NoteNumbering };
export type FieldAst = {
  container: { documentPart: string; properties: { core: Record<string, unknown>; extended: Record<string, unknown>; custom: ReadonlyArray<{ name: string; value: unknown }> } };
  word: {
    fields: FieldRecord[]; blocks: readonly Block[]; bookmarks: Bookmark[];
    glossary?: Array<{ name: string; blocks: Block[] }>;
    styles?: Array<{ id: string; name: string }>;
    bibliography?: WordBibliography;
    defaultLanguage?: { language?: string };
    numbering?: FieldNumbering;
    mailMergeSource?: WordMailMergeSource;
    settings?: { documentVariables?: Array<{ name: string; value: string }>; template?: { target?: string }; };
    noteNumbering?: NoteNumbering;
    sections?: readonly NoteSection[];
  };
};
type RefreshInput = {
  kind?: string;
  fieldIds?: string[];
  changedParagraphIds?: string[];
  filePath?: string;
  sourceByteLength?: number;
  userProfile?: unknown;
  mailMerge?: WordMergeRequest;
  mergeAnswers?: ReadonlyMap<string,string>;
  now?: string;
  locale?: string;
  timeZone?: string;
  pagination?: WordPageMap;
};
type Instruction = NonNullable<ReturnType<typeof parseWordFieldInstruction>>;
type FieldValue = string | number | boolean | Date;
type FieldWrite = { paragraphId: string; ordinal: number; instruction: string; result: string; dirty: false; indexEdits?: readonly WordIndexPatch[] };
const valueSwitches: Record<string, string[]> = {
  ...wordMergeSwitches, FILLIN: ['d'],
  HYPERLINK: ['l', 'o', 't'], SEQ: ['r', 's'], LISTNUM: ['l', 's'], SYMBOL: ['f', 's'], STYLEREF: [], NOTEREF: [],
};
const dateCommands = new Set(['CREATEDATE', 'PRINTDATE', 'SAVEDATE', 'DATE', 'TIME']);
const sectionFields = new Set(['SECTION', 'SECTIONPAGES']);
const userFieldNames = { USERNAME: 'name', USERINITIALS: 'initials', USERADDRESS: 'address' } as const;

function paragraphs(blocks: readonly Block[]): Block[] {
  return blocks.flatMap(block => block.type === 'table'
    ? (block.rows ?? []).flatMap(row => (row.cells ?? []).flatMap(cell => paragraphs(cell.blocks)))
    : block.type === 'paragraph' ? [block] : []);
}

function switchValue(field: Instruction, key: string): string | undefined {
  const value = field.switches.get(key)?.at(-1);
  return typeof value === 'string' ? value : undefined;
}
const keyOf = (value: string) => value.toLowerCase();

function referenceInputs(ast: FieldAst, pagination?: WordPageMap) {
  return {
    fields: ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart),
    bookmarks: ast.word.bookmarks,
    paragraphs: paragraphs(ast.word.blocks),
    ...optionalField('styles', ast.word.styles),
    pages: pagination?.paragraphs ?? {},
    ...optionalField('fieldPages', pagination?.fields),
  };
}

export function evaluateWordReferenceField(ast: FieldAst, instruction: string, options: RefreshInput = {},
  reference?: { document: FieldAst; pagination: WordPageMap }, indexRow?: (row:WordIndexRow)=>void) {
  const local = referenceInputs(ast,options.pagination);
  // Preserve the cache if a routine update cannot read the linked entries.
  if (!reference && local.fields.some(f=>!f.hiddenByParent && /^RD(?:\s|$)/iu.test(f.instruction.trim()))) return;
  return wordReferenceFieldResult(instruction,{...local,...optionalField('locale', options.locale),...optionalField('indexRow', indexRow)},
    reference && referenceInputs(reference.document,reference.pagination));
}

export function evaluateWordFieldResults(ast: FieldAst, options: RefreshInput) {
  return fieldResults(ast, options);
}

// The form writer persists the answer and its ffData together. Evaluate
// other caches against that confirmed answer without exposing a partially
// edited tree or re-reading stale text from the current run.
export function evaluateLegacyFormExit(ast:FieldAst, options:RefreshInput, id:string, result:string) {
  return fieldResults(ast,options,undefined,{id,result});
}

function fieldResults(ast: FieldAst, options: RefreshInput, prepared?: ReturnType<typeof wordStatistics>,
    answer?: {id:string; result:string}): { writes: FieldWrite[]; unresolved: string[]; problems: Map<string, FieldProblem>; skipped?: boolean } {
  let statistics = prepared;
  const bodyFields = ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart);
  const requested = options.fieldIds;
  if (requested !== undefined && (!isList(requested) || requested.length === 0 || requested.length > 10_000
    || new Set(requested).size !== requested.length || requested.some(id => typeof id !== 'string'))) {
    throw new Error('DOCX field refresh requires a valid field selection');
  }
  const byId = new Map(bodyFields.map(field => [field.id, field]));
  if (requested?.some(id => !byId.has(id))) throw new Error('DOCX field refresh selection is no longer available');
  let chosen = requested && new Set(requested);
  const blocks = paragraphs(ast.word.blocks);
  const positions = new Map(blocks.map((block, index) => [block.id, index]));
  const bookmarks = new Map(ast.word.bookmarks.filter(b=>b.shadowedBy===undefined).map(bookmark => [keyOf(bookmark.name), bookmark]));
  const sorted = [...bodyFields].sort((a,b) =>
    (positions.get(a.paragraphId) ?? 0) - (positions.get(b.paragraphId) ?? 0)
      || (a.sourceOrder ?? a.ordinal) - (b.sourceOrder ?? b.ordinal));
  const dependencies = fieldDependencies({ ...ast.word, fields: sorted });
  const problems = new Map<string, FieldProblem>();
  if (options.changedParagraphIds !== undefined) {
    const changed = options.changedParagraphIds;
    if (requested || !isList(changed) || !changed.length || changed.length>10_000 ||
        changed.some(id=>typeof id!=='string' || !positions.has(id))) {
      throw new Error('DOCX field refresh requires current source paragraphs or an explicit field selection');
    }
    const affected = new Set(changed);
    const affectedMarks = new Set<string>();
    for (const [name,mark] of bookmarks) {
      const start=positions.get(mark.startParagraphId), end=positions.get(mark.endParagraphId ?? mark.startParagraphId);
      if (start!==undefined && end!==undefined && changed.some(id => {
        const offset = positions.get(id);
        return offset !== undefined && offset >= start && offset <= end && bookmarkContains(ast.word.blocks, mark, id);
      }))
        affectedMarks.add(name);
    }
    const heading = blocks.some(p=>p.id && affected.has(p.id) && (p.outlineLevel!==undefined || p.styleId));
    const pending = new Set<string>();
    chosen = pending;
    for (const id of dependencies.order) {
      const dependenciesForField = dependencies.nodes.get(id);
      if (!dependenciesForField) continue;
      const {sources,inputs} = dependenciesForField;
      if (inputs.some(upstream=>pending.has(upstream)) || sources.some(source=>
        source.type==='paragraph' && affected.has(source.key) || source.type==='bookmark' && affectedMarks.has(source.key) || source.type==='headings' && heading ||
        source.type==='pagination' && !!options.pagination || source.type==='numbering')) chosen.add(id);
    }
  }
  const variables = new Map(ast.word.settings?.documentVariables?.map(item => [keyOf(item.name), item.value]));
  const properties = ast.container.properties;
  const profile = fieldUserProfile(options.userProfile);
  const mailMerge = createWordMailMergeCursor(ast.word.mailMergeSource, options.mailMerge, compareFieldOperands);
  const nextListFieldValue = createWordListFieldCounter(ast.word.numbering, blocks);
  const custom = new Map(properties.custom.map(item => [keyOf(item.name), item.value]));
  const sequences = new Map<string, { count: number; location: number }>();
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
    return blocks.slice(start, end + 1).filter(block=>bookmarkContains(ast.word.blocks,bookmark,block.id))
    .map(block => bookmarkFragments(block,block.id === bookmark.startParagraphId ? bookmark.startOffset : 0,
      block.id === bookmark.endParagraphId ? bookmark.endOffset : undefined,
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

  // Count by reference order, independently for both note kinds. References
  // can be in table cells, while section boundaries address top-level blocks.
  const noteLabels = new Map<string, Map<string, string | undefined>>();
  function labelsFor(type: string) {
    const existing = noteLabels.get(type);
    if (existing) return existing;
    const labels = new Map<string, string | undefined>();
    const sections = ast.word.sections ?? [];
    const fallback: NoteSection = { endBlockIndex: ast.word.blocks.length };
    const next = wordFootnoteCounter(ast.word, type);
    let index = 0;
    let uncertain = false;
    let previous: NoteSection | undefined;
    for (const [top, owner] of ast.word.blocks.entries()) {
      while (index < sections.length && top >= itemAt(sections, index).endBlockIndex) index++;
      const section = sections[index] ?? fallback;
      const restart = section.noteNumbering?.[type]?.restart ?? ast.word.noteNumbering?.[type]?.restart;
      for (const block of paragraphs([owner])) {
        let offset = 0;
        for (const run of block.runs ?? []) {
          const ref = run.noteReference;
          const start = offset;
          offset += run.text?.length ?? 0;
          if (ref?.noteType !== type || labels.has(ref.noteId)) continue;
          let label = ref.customMark;
          if (!label) {
            const page = block.id ? wordPageAt(options.pagination, block.id, start)?.physical : undefined;
            if (restart === 'eachSect' && section !== previous) uncertain = false;
            if (restart === 'eachPage' && page === undefined) uncertain = true;
            const number = next({ section, ...optionalField('page', page) });
            if (!uncertain) label = pageNumberText(number.value, number.format);
            previous = section;
          }
          labels.set(ref.noteId, label !== undefined && ref.brackets ? '[' + label + ']' : label);
        }
      }
    }
    noteLabels.set(type, labels);
    return labels;
  }

  function referenceNote(bookmark: Bookmark): string | undefined {
    const start = positions.get(bookmark.startParagraphId);
    const end = positions.get(bookmark.endParagraphId ?? bookmark.startParagraphId);
    if (start === undefined || end === undefined) return undefined;
    for (let at = start; at <= end; at++) {
      if (!bookmarkContains(ast.word.blocks,bookmark,blocks[at]?.id)) continue;
      let offset = 0;
      for (const run of blocks[at]?.runs ?? []) {
        const ref = run.noteReference;
        if (ref && (at > start || offset >= bookmark.startOffset)
          && (at < end || bookmark.endOffset === undefined || offset <= bookmark.endOffset)) {
          return labelsFor(ref.noteType).get(ref.noteId);
        }
        offset += run.text?.length ?? 0;
      }
    }
    return undefined;
  }

  function evaluate(field: FieldRecord, instruction: Instruction, source: string): FieldValue | undefined {
    const { command, args, switches } = instruction;
    const first = args[0], name = first?.toLowerCase();
    const location = positions.get(field.paragraphId);
    const page = options.pagination?.fields?.[field.id] ?? options.pagination?.paragraphs?.[field.paragraphId];
    // Transitional INFO selects a document property by keyword. It must
    // never dispatch another instruction or fall back to the user's profile.
    const property = command === 'INFO' && args.length === 1 ? (first ?? '').toUpperCase() : command;
    if (Object.hasOwn(metadataFields, property)) {
      const source = readProperty(metadataFields[property]);
      return dateCommands.has(property) ? toDate(source) : source;
    }
    if (command === 'INFO' && args.length === 1 && name && Object.hasOwn(namedProperties, name)) {
      return readProperty(namedProperties[name]);
    }
    if (command === 'DATE' || command === 'TIME') return now;
    if (wordMergeOpcodes.has(command)) return mailMerge?.evaluate(instruction);
    if (args.length === 0 && hasKey(userFieldNames,command)) return profile[userFieldNames[command]];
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
    if (command === 'FILLIN') return options.mergeAnswers?.get(field.id) ?? field.result;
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
    if (command === 'NUMPAGES') return options.pagination && Number.isSafeInteger(options.pagination.count) && options.pagination.count > 0 ? options.pagination.count : undefined;
    if (command === 'PAGE') return page?.label;
    if (sectionFields.has(command)) {
      const value = command === 'SECTION' ? page?.section : page?.sectionPages;
      return value !== undefined && Number.isSafeInteger(value) && value > 0 ? value : undefined;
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
      assigned.set(name, itemAt(args, 1));
      return '';
    }
    if (command === 'SEQ' && name && location !== undefined) {
      if (switches.has('n') && switches.has('c')) return undefined;
      const level = switchValue(instruction, 's');
      if (level !== undefined && !/^[1-9]$/u.test(level)) return undefined;
      const prior = sequences.get(name);
      const end = field.ordinal < 0 ? location : location + 1;
      const restart = level !== undefined && prior && blocks.slice(prior.location + 1, end)
        .some(block => block.outlineLevel === Number(level) - 1);
      const current = restart ? 0 : prior?.count ?? 0;
      const reset = switchValue(instruction, 'r');
      const next = reset === undefined ? switches.has('c') ? current : current + 1 : Number(reset);
      if (!Number.isSafeInteger(next)) return undefined;
      sequences.set(name, { count: next, location });
      return switches.has('h') && !switches.has('*') ? '' : next;
    }
    if (command === 'STYLEREF' && name && location !== undefined && switches.size === 0) {
      const style = ast.word.styles?.find(item => keyOf(item.id) === name || keyOf(item.name) === name)?.id ?? first;
      return (blocks.slice(0, location).findLast(block => block.styleId === style)
        ?? blocks.slice(location + 1).find(block => block.styleId === style))?.text;
    }
    if (command === 'COMPARE' && args.length === 3 || command === 'IF' && args.length === 5) {
      const matched = compareFieldOperands(itemAt(args, 0), itemAt(args, 1), itemAt(args, 2));
      if (matched === undefined) return undefined;
      return command === 'COMPARE' ? matched ? 1 : 0 : args[matched ? 3 : 4];
    }
    if (command === 'QUOTE') return args.length ? args.join('') : undefined;
    if (command === 'SYMBOL') return wordSymbolField(instruction)?.text;
    if (field.legacyForm?.enabled === false) return undefined;
    if (command === 'FORMTEXT' && field.legacyForm?.type === 'text') {
      const text = field.result || scalar(field.legacyForm.defaultValue);
      return typeof text === 'string' && validFormText(field.legacyForm, text) ? text : undefined;
    }
    if (command === 'FORMCHECKBOX' && field.legacyForm?.type === 'checkbox') {
      return field.legacyForm.checked ?? field.legacyForm.defaultValue ? '☒' : '☐';
    }
    if (command === 'FORMDROPDOWN' && field.legacyForm?.type === 'dropdown') {
      const list = field.legacyForm;
      const label = list.options?.[list.selectedIndex ?? -1]
        ?? list.options?.[list.defaultIndex ?? -1] ?? list.options?.[0];
      // An external edit can remove a candidate while leaving its former index.
      // Never reinterpret a surviving cached label as a different selection.
      return list.selectedIndex !== undefined && field.result && !list.options?.includes(field.result) ? undefined : label;
    }
    if (command === 'NUMWORDS' || command === 'NUMCHARS') {
      // app.xml is the prior producer's snapshot. Recalculate only when
      // explicitly evaluating fields, never while opening a saved cache.
      statistics ??= wordStatistics(ast.word,'',undefined,false);
      return command === 'NUMCHARS' ? statistics.characters : statistics.words;
    }
    return undefined;
  }

  for (const id of dependencies.order) {
    const field = byId.get(id);
    if (!field) continue;
    if (answer?.id===field.id) {
      results.set(field.id,answer.result);
      continue;
    }
    let problem = dependencies.nodes.get(id)?.problem;
    if (!problem && field.indexRows) {
      results.set(id,field.result);
      if (chosen && !chosen.has(id) || field.locked) continue;
      const rows:WordIndexRow[]=[];
      const value=options.kind==='word.refreshFields'
        ? evaluateWordReferenceField(ast,field.instruction,options,undefined,row=>rows.push(row)) : undefined;
      const cache=value===undefined ? undefined : matchWordIndexRows(field.indexRows,rows);
      if (cache) {
        results.set(id,cache.result);
        if (cache.indexEdits.length || field.dirty)
          writes.push({ paragraphId:field.paragraphId, ordinal:field.ordinal, instruction:field.instruction, dirty:false, ...cache });
        continue;
      }
      problem=value===undefined ? 'field-index-source' : 'field-index-layout';
    }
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
    if (field.intrinsic && !field.locked) {
      const result=field.intrinsic.text;
      results.set(field.id,result);
      // Refresh a simple cache. For complex fields only remove a legacy
      // result run if present, without fabricating a persisted cache.
      const needsUpdate=field.representation==='simple' ? result!==original : field.boundaries?.some(b=>b.kind==='separate');
      if ((!chosen || chosen.has(field.id)) && (field.dirty || needsUpdate))
        writes.push({paragraphId:field.paragraphId,ordinal:field.ordinal,instruction:field.instruction,result,dirty:false});
      continue;
    }
    const selected = (!chosen || chosen.has(field.id)) && !field.locked;
    const evaluated = instruction && (!field.locked || keyword === 'SET' || keyword === 'SEQ' || keyword === 'LISTNUM' || keyword === 'ASK') ? evaluate(field, instruction, source) : undefined;
    const currentBlock = blocks[positions.get(field.paragraphId) ?? -1];
    const fieldLanguage = options.locale !== undefined ? locale : supportedFieldLanguage(currentBlock?.runs?.find(run => run.fieldId === field.id)?.language) ?? locale;
    const formula=source.trimStart().startsWith('=') && !field.locked ? evaluateWordFormula(ast.word.blocks,field.paragraphId,source,{
      locale:fieldLanguage,
      bookmark(name) {
        const mark=bookmarks.get(name);
        return assigned.get(name) ?? (mark && bookmarkText(mark));
      },
      paragraph(id,text) {
        const index=positions.get(id);
        if (index===undefined) return text;
        return bookmarkFragments(itemAt(blocks, index)).map(part=>{
          const upstream=part.fieldId && byId.get(part.fieldId);
          return part.whole && upstream && (!chosen || chosen.has(upstream.id)) && part.text===upstream.result
            ? results.get(upstream.id) ?? part.text : part.text;
        }).join('');
      },
    }) : undefined;
    if (selected && formula?.unsupportedFormat) problems.set(field.id,'field-format-unsupported');
    if (selected && formula?.error) problems.set(field.id,formula.error==='#DIV/0!'?'field-formula-division-by-zero'
      : formula.error==='#REF!'?'field-formula-invalid-reference':'field-formula-error');
    const result = formula ? formula.error ?? formula.details?.result
      : instruction && evaluated !== undefined ? formatWordFieldResult(evaluated, instruction, fieldLanguage, options.timeZone) : undefined;
    results.set(field.id, field.locked ? original : result ?? original);
    if (!selected || field.hiddenByParent && !chosen?.has(field.id)) continue;
    if (result === undefined) unresolved.push(field.id);
    else if ((result !== original || field.dirty) && result.length <= 100_000) {
      writes.push({ paragraphId: field.paragraphId, ordinal: field.ordinal, instruction: field.instruction, result, dirty: false });
    }
  }
  if (!prepared && statistics && (writes.length || answer)) {
    // A full refresh may also replace another visible cache. Count that
    // revision once, before publishing NUM* and their dependents together.
    const updated = new Map<string,string>();
    const ids = new Map(bodyFields.map(f=>[f.paragraphId+'/'+f.ordinal,f.id]));
    if (answer) updated.set(answer.id,answer.result);
    for (const write of writes) {
      const id = ids.get(write.paragraphId+'/'+write.ordinal);
      if (id && !/^(?:NUMWORDS|NUMCHARS)(?:\s|$)/iu.test(write.instruction)) updated.set(id,write.result);
    }
    if (updated.size) {
      const next = wordStatistics(ast.word,'',undefined,false,updated);
      if (next.characters !== statistics.characters || next.words !== statistics.words)
        return fieldResults(ast, {...options, now:now.toISOString()}, next, answer);
    }
  }
  return { writes, unresolved, problems, ...(mailMerge ? { skipped: mailMerge.skipped } : {}) };
}

function fieldUserProfile(input: unknown): { name?: string; initials?: string; address?: string } {
  if (input === undefined) return {};
  if (!isObject(input)) throw new TypeError('Invalid DOCX field user profile');
  const values = input;
  const clean = (key: string, limit: number, controls: RegExp) => {
    const raw = values[key];
    if (raw === undefined) return undefined;
    if (typeof raw !== 'string') throw new TypeError('Invalid DOCX field user information');
    const value = raw.replace(/\r\n?/gu, '\n').trim();
    if (value.length > limit || controls.test(value)) throw new TypeError('Invalid DOCX field user information');
    return value || undefined;
  };
  return {
    ...optionalField('name', clean('name', 256, /[\u0000-\u001f]/u)),
    ...optionalField('initials', clean('initials', 32, /[\u0000-\u001f]/u)),
    ...optionalField('address', clean('address', 4096, /[\u0000-\u0008\u000b-\u001f]/u)),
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
  } else if (numericMask!==undefined) {
    if (typeof value === 'boolean') return undefined;
    const formatted = wordNumberPicture(Number(value),numericMask,locale);
    if(formatted===undefined)return undefined;
    result=formatted;
  } else result = typeof value === 'boolean' ? value ? 'True' : 'False' : String(value);
  for (const format of field.switches.get('*') ?? []) {
    if (typeof format !== 'string') return undefined;
    const formatted=wordResultSwitch(result,format,locale);
    if(formatted===undefined)return undefined;
    result=formatted;
  }
  return result;
}

export function formatWordDate(date: Date, mask: string, locale: string, timeZone: string): string {
  const parsed = Object.fromEntries(new Intl.DateTimeFormat('en-US', { timeZone, year: 'numeric', month: 'numeric', day: 'numeric',
    hour: 'numeric', minute: 'numeric', second: 'numeric', hourCycle: 'h23' }).formatToParts(date).map(part => [part.type, Number(part.value)]));
  const year = parsed.year, month = parsed.month, day = parsed.day, hour = parsed.hour, minute = parsed.minute, second = parsed.second;
  if (year === undefined || month === undefined || day === undefined || hour === undefined || minute === undefined || second === undefined) {
    throw new RangeError('Word date formatting requires all six date and time fields');
  }
  const symbols: Record<string, number> = {
    yyyy: year, yy: year % 100, M: month, MM: month,
    d: day, dd: day, H: hour, HH: hour,
    h: hour % 12 || 12, hh: hour % 12 || 12,
    m: minute, mm: minute, s: second, ss: second,
  };
  return mask.replace(/\\.|'(?:[^']|'')*'|AM\/PM|am\/pm|yyyy|yy|MMMM|MMM|MM?|dddd|ddd|dd?|HH?|hh?|mm?|ss?/gu, token => {
    if (token.startsWith('\\')) return token.slice(1);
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
