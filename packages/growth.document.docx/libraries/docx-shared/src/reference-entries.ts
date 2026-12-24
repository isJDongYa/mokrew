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
import { parseWordFieldInstruction } from './field-syntax.js';

type Instruction = NonNullable<ReturnType<typeof parseWordFieldInstruction>>;
type EntryLayout = { bold?: boolean; italic?: boolean; bookmark?: string };
type IndexEntry = EntryLayout & {
  kind: 'index'; entry: string[]; identifier: string; crossReference?: string; phonetic?: string;
};
type AuthorityEntry = EntryLayout & { kind: 'authority'; category: number; short?: string; long?: string };
type ContentsEntry = { kind: 'contents'; text: string; identifier?: string; level: number; omitPage: boolean };
type ReferenceEntry = IndexEntry | AuthorityEntry | ContentsEntry;
type ReferenceField = { id?: string; instruction: string; paragraphId: string; sourcePartPath?: string; hiddenByParent?: boolean };
type PagePosition = { label: string; section: number; sectionPages: number; physical?: number };
type Bookmark = { name: string; startParagraphId: string; endParagraphId?: string };
export type WordIndexRow = { indent:string; label:string; suffix:string[] };
export function indexRefreshNotice(reason:string):readonly [string,string] {
  switch (reason) {
    case 'field-index-source': return ['无法核对索引条目、书签或分页，已保留原结果。','Kept the saved index. Check the entries, bookmarks and page numbers.'];
    case 'field-index-layout': return ['索引条目和原有段落或文字格式无法对应，已保留原结果。','Kept the saved index. Entries no longer match the existing paragraphs or formatting.'];
    case 'unclosed-begin': return ['索引域缺少结束标记，已保留原结果。','Kept the saved index. The field has no closing marker.'];
    case 'field-locked': return ['索引域已锁定，已保留原结果。','Kept the saved index. The field is locked.'];
    case 'tracked': return ['修订模式下不能更新索引。','Turn off change tracking before updating the index.'];
    case 'protected': return ['文档保护不允许更新索引。','Document protection prevents updating the index.'];
    default: return ['多段索引的边界、交叉标记或格式无法安全分离，已保留原结果。','Kept the multi-paragraph index. Check field boundaries, overlapping marks and formatting.'];
  }
}
type ReferenceOptions = {
  indexRow?: (row:WordIndexRow)=>void;
  fields: ReferenceField[];
  bookmarks: Bookmark[];
  paragraphs: ReadonlyArray<{ id?: string; text?: string; outlineLevel?: number; styleId?: string }>;
  styles?: ReadonlyArray<{ id: string; name: string }>;
  pages: Record<string, PagePosition>;
  fieldPages?: Record<string, PagePosition>;
  locale?: string;
};
type IndexedEntry = {
  entry: string[];
  references: Array<{ label: string; final?: string; page?: string; finalPage?: string }>;
  crossReferences: string[];
};

const value = (field: Instruction, key: string) => {
  const item = field.switches.get(key)?.at(-1);
  return typeof item === 'string' ? item : undefined;
};
const lower = (value: string) => value.toLowerCase();
const markerSwitches = { XE: ['f', 'r', 't', 'y'], TA: ['c', 'l', 'r', 's'], TC: ['f', 'l'] } as const;
const markerFlags = { XE: ['b', 'i'], TA: ['b', 'i'], TC: ['n'] } as const;
const publicationCategories = [
  'Cases', 'Statutes', 'Other Authorities', 'Rules', 'Treatises', 'Regulations', 'Constitutional Provisions',
];
const wordFormatSwitches = ['*', '#', '@'];

function switchesSupported(field: Instruction, valueKeys: readonly string[], flags: readonly string[]): boolean {
  return [...field.switches.keys()].every(key => valueKeys.includes(key) || flags.includes(key) || wordFormatSwitches.includes(key));
}

function smallPositiveInteger(value: string | undefined, max: number): number | undefined {
  if (value === undefined || !/^[1-9]\d*$/u.test(value)) return undefined;
  const number = Number(value);
  return number <= max ? number : undefined;
}

function parseRange(input: string | undefined, maximum: number, fallback: readonly [number, number]) {
  if (input === undefined) return fallback;
  const match = /^([1-9]\d*)(?:\s*[-–]\s*([1-9]\d*))?$/u.exec(input);
  if (!match) return undefined;
  const first = Number(match[1]), last = Number(match[2] ?? match[1]);
  return first <= last && last <= maximum ? [first, last] as const : undefined;
}

export function readWordReferenceEntry(instruction: string): ReferenceEntry | undefined {
  const keyword = instruction.trim().split(/\s/u, 1)[0]?.toUpperCase();
  if (keyword !== 'XE' && keyword !== 'TA' && keyword !== 'TC') return undefined;
  const field = parseWordFieldInstruction(instruction, markerSwitches[keyword]);
  if (!field || !switchesSupported(field, markerSwitches[keyword], markerFlags[keyword])) return undefined;
  const bookmark = value(field, 'r');
  const layout = { ...(bookmark===undefined?{}:{bookmark}), bold: field.switches.has('b'), italic: field.switches.has('i') };
  if (keyword === 'TA') {
    const long = value(field, 'l'), short = value(field, 's'), source = value(field, 'c');
    const category = source === undefined ? 1 : smallPositiveInteger(source, 16);
    if ((!long && !short) || !category || field.args.length) return undefined;
    return { kind: 'authority', category, ...(short===undefined?{}:{short}), ...(long===undefined?{}:{long}), ...layout };
  }
  if (field.args.length !== 1 || !field.args[0]?.trim()) return undefined;
  const text = field.args[0].trim();
  const identifier = value(field, 'f');
  if (keyword === 'TC') {
    const source = value(field, 'l');
    const level = source === undefined ? 1 : smallPositiveInteger(source, 9);
    return level ? { kind: 'contents', text, ...(identifier===undefined?{}:{identifier}), level, omitPage: field.switches.has('n') } : undefined;
  }
  const entry = text.split(/(?<!\\):/u).map(part => part.replace(/\\:/gu, ':').trim());
  const crossReference=value(field,'t'), phonetic=value(field,'y');
  return entry.length <= 3 && entry.every(Boolean) ? { kind: 'index', entry, identifier: identifier ?? 'i',
    ...(crossReference===undefined?{}:{crossReference}), ...(phonetic===undefined?{}:{phonetic}), ...layout } : undefined;
}

export function nativeIndexEntryInstruction(entry: unknown, subentry: unknown, identifier: unknown, crossReference: unknown): string {
  function validated(input: unknown, max: number) {
    if (typeof input !== 'string' || input.length > max || /[\u0000-\u001f]/u.test(input)) throw new Error('Invalid DOCX index entry');
    return input.trim();
  }
  const main = validated(entry, 255);
  const sub = subentry === undefined ? '' : validated(subentry, 255);
  const type = identifier === undefined ? '' : validated(identifier, 1);
  const reference = crossReference === undefined ? '' : validated(crossReference, 255);
  if (!main || type && !/^\p{L}$/u.test(type)) throw new Error('A DOCX index entry requires a heading and a one-letter type');
  const entryText = [main, sub].filter(Boolean).map(part => part.replaceAll(':', '\\:')).join(':');
  return 'XE ' + JSON.stringify(entryText)
    + (type ? ' \\f ' + JSON.stringify(type) : '')
    + (reference ? ' \\t ' + JSON.stringify(reference) : '');
}

export function wordIndexInstruction(settings:{
  identifier?:string;columns?:number;sortBy?:string;rightAlign?:boolean;runIn?:boolean;
},hasChinese:boolean) {
  const type=settings.identifier?.trim(),columns=settings.columns??1;
  const code=settings.sortBy==='pinyin'?'2052':settings.sortBy==='stroke'&&hasChinese?'133124':'';
  return 'INDEX' + (type ? ' \\f ' + JSON.stringify(type) : '') + (settings.runIn ? ' \\r' : '')
    + (columns>1?' \\c "'+columns+'"':'')+(code?' \\z "'+code+'"':'')
    + (settings.rightAlign && !settings.runIn?' \\e "\t"':'');
}

export function wordIndexColumns(instruction:string) {
  if(!/^\s*INDEX\s/iu.test(instruction))return 1;
  const parsed=parseWordFieldInstruction(instruction,['b','c','e','f','g','h','k','l','p','z']);
  return parsed ? smallPositiveInteger(value(parsed,'c'),4)??1 : 1;
}

export function wordReferenceFieldResult(instruction: string, options: ReferenceOptions, reference?: ReferenceOptions): string | undefined {
  const keyword = instruction.trim().split(/\s/u, 1)[0]?.toUpperCase();
  if (keyword !== 'INDEX' && keyword !== 'TOA' && keyword !== 'TOC') return undefined;
  const values = keyword === 'INDEX' ? ['b', 'c', 'e', 'f', 'g', 'h', 'k', 'l', 'p', 'z']
    : keyword === 'TOA' ? ['b', 'c', 'e', 'g', 'l'] : ['b', 'l', 'o', 'p', 't'];
  const flags = keyword === 'INDEX' ? ['r'] : keyword === 'TOA' ? ['h'] : ['u', 'w', 'x', 'z'];
  const optional = keyword === 'TOC' ? ['f', 'n'] : [];
  const field = parseWordFieldInstruction(instruction, values, optional);
  if (!field || field.args.length || !switchesSupported(field, [...values, ...optional], flags)) return undefined;

  const positions = new Map(options.paragraphs.map((paragraph, index) => [paragraph.id, index]));
  const byBookmark = new Map([...options.bookmarks].reverse().map(bookmark => [lower(bookmark.name), bookmark]));
  const scopeName = value(field, 'b');
  const scope = scopeName && byBookmark.get(lower(scopeName));
  const start = scope ? positions.get(scope.startParagraphId) : 0;
  const end = scope ? positions.get(scope.endParagraphId) : options.paragraphs.length - 1;
  if (scopeName && !scope || start === undefined || end === undefined || start > end) return undefined;
  const inScope = (id: string | undefined) => {
    const index = positions.get(id);
    return index !== undefined && start <= index && index <= end;
  };
  // Paragraphs, bookmarks and physical page numbers are local to the
  // document that declares the entry. A bookmark scope stays in its owner.
  const collect = (owner: ReferenceOptions, local: boolean) => {
    const anchors = local ? byBookmark : new Map([...owner.bookmarks].reverse().map(b=>[lower(b.name),b]));
    const body = local ? undefined : new Set(owner.paragraphs.map(p=>p.id));
    return owner.fields.flatMap(item => {
      if (item.hiddenByParent || !(body ? body.has(item.paragraphId) : inScope(item.paragraphId))) return [];
      const entry = readWordReferenceEntry(item.instruction);
      return entry ? [{ ...entry, id: item.id, paragraphId: item.paragraphId, owner, anchors, local }] : [];
    });
  };
  const entries = collect(options,true);
  if (reference && !scopeName && keyword !== 'TOC') entries.push(...collect(reference,false));

  if (keyword === 'TOC') {
    const tcOnly = field.switches.has('f') || field.switches.has('l');
    const includeHeadings = field.switches.has('o') || field.switches.has('u') || !tcOnly && !field.switches.has('t');
    const levels = parseRange(value(field, 'o'), 9, [1, 9]);
    const entryLevels = parseRange(value(field, 'l'), 9, [1, 9]);
    const omitLevels = field.switches.has('n') ? parseRange(value(field, 'n'), 9, [1, 9]) : undefined;
    if (!levels || !entryLevels || field.switches.has('n') && !omitLevels) return undefined;
    const styleList = value(field, 't');
    const names = new Map<string, number>();
    if (styleList) {
      const items = styleList.split(/[,;]/u).map(part => part.trim());
      if (items.length % 2) return undefined;
      for (let i = 0; i < items.length; i += 2) {
        const level = smallPositiveInteger(items[i + 1], 9);
        const name = items[i];
        if (!level || !name) return undefined;
        names.set(lower(name), level);
      }
    }
    const styleNames = new Map((options.styles ?? []).map(style => [style.id, lower(style.name)]));
    const rows: Array<{ id: string; label: string; level: number; noPage?: boolean; fieldId?: string }> = [];
    for (const paragraph of options.paragraphs) {
      if (!paragraph.id || !inScope(paragraph.id) || !paragraph.text?.trim()) continue;
      const mapped = paragraph.styleId && (names.get(lower(paragraph.styleId)) ?? names.get(styleNames.get(paragraph.styleId) ?? ''));
      const outlineLevel = paragraph.outlineLevel === undefined ? undefined : paragraph.outlineLevel + 1;
      const level = mapped || (includeHeadings && outlineLevel && outlineLevel >= levels[0] && outlineLevel <= levels[1] ? outlineLevel : undefined);
      if (level) {
        const label = (field.switches.has('w') ? paragraph.text : paragraph.text.replace(/\t/gu, ' ')).trim();
        rows.push({ id: paragraph.id, label: field.switches.has('x') ? label : label.replace(/[\r\n]+/gu, ' '), level });
      }
    }
    if (tcOnly) {
      const identifier = value(field, 'f');
      for (const entry of entries) if (entry.kind === 'contents' && entry.level >= entryLevels[0] && entry.level <= entryLevels[1]
        && (!identifier || lower(entry.identifier ?? '') === lower(identifier))) {
        rows.push({ id: entry.paragraphId, label: entry.text, level: entry.level, noPage: entry.omitPage, ...(entry.id===undefined?{}:{fieldId:entry.id}) });
      }
    }
    if (!rows.length) return undefined;
    rows.sort((a, b) => (positions.get(a.id) ?? 0) - (positions.get(b.id) ?? 0));
    const separator = value(field, 'p') ?? '\t';
    const output: string[] = [];
    for (const row of rows) {
      const omit = row.noPage || omitLevels && row.level >= omitLevels[0] && row.level <= omitLevels[1];
      const page = (row.fieldId && options.fieldPages?.[row.fieldId] || options.pages[row.id])?.label;
      if (!omit && !page) return undefined;
      output.push((row.level > 1 ? '  '.repeat(row.level - 1) : '') + row.label + (omit ? '' : separator + page));
    }
    return output.join('\n');
  }

  const sortCode=keyword==='INDEX'?value(field,'z'):undefined;
  if (keyword==='INDEX' && (field.switches.has('c')&&!smallPositiveInteger(value(field,'c'),4)
      || sortCode!==undefined && !['2052','133124'].includes(sortCode))) return undefined;
  const sortLocale=sortCode==='133124'?'zh-CN-u-co-stroke':sortCode==='2052'?'zh-CN-u-co-pinyin':options.locale??'en-US';
  const collator = new Intl.Collator(sortLocale, { sensitivity: 'base', numeric: true });
  const groups = new Map<string, IndexedEntry>();
  const candidateType = lower(value(field, 'f') ?? 'i');
  const category = keyword === 'TOA' ? smallPositiveInteger(value(field, 'c'), 16) : undefined;
  if (keyword === 'TOA' && !category) return undefined;
  const authorities = new Map(entries.flatMap(entry => entry.kind === 'authority' && entry.short && entry.long
    ? [[entry.category + ':' + lower(entry.short), entry.long] as const] : []));
  for (const entry of entries) {
    if (entry.kind === 'contents') continue;
    if (entry.kind === 'index' && (keyword !== 'INDEX' || lower(entry.identifier) !== candidateType)) continue;
    if (entry.kind === 'authority' && (keyword !== 'TOA' || entry.category !== category)) continue;
    // Preserve caches when these switches require presentation the formatter cannot emit.
    if (entry.bold || entry.italic || entry.kind === 'index' && entry.phonetic) return undefined;
    const long = entry.kind === 'authority' ? entry.long ?? authorities.get(entry.category + ':' + lower(entry.short ?? '')) : undefined;
    const labels = entry.kind === 'index' ? entry.entry : long ? [long] : undefined;
    if (!labels) return undefined;
    const range = value(field, 'p');
    if (range) {
      const match = /^([a-z])-([a-z])$/iu.exec(range);
      if (!match?.[1] || !match[2] || labels[0] === undefined) return undefined;
      const letter = lower(labels[0]).slice(0, 1);
      if (letter < lower(match[1]) || letter > lower(match[2])) continue;
    }
    const key = labels.map(lower).join('\u0000');
    const group = groups.get(key) ?? { entry: labels, references: [], crossReferences: [] };
    groups.set(key, group);
    if (entry.kind === 'index' && entry.crossReference) {
      if (!group.crossReferences.includes(entry.crossReference)) group.crossReferences.push(entry.crossReference);
      continue;
    }
    const anchor = entry.bookmark ? entry.anchors.get(lower(entry.bookmark)) : undefined;
    if (entry.bookmark && !anchor) return undefined;
    const page = anchor ? entry.owner.pages[anchor.startParagraphId]
      : entry.id && entry.owner.fieldPages?.[entry.id] || entry.owner.pages[entry.paragraphId];
    const last = anchor?.endParagraphId ? entry.owner.pages[anchor.endParagraphId] : undefined;
    if (!page || anchor && !last) return undefined;
    if (reference && [page,last].some(item=>item && (typeof item.label!=='string' || !item.label.trim() ||
        item.label.length>30 || /[\x00-\x1f]/u.test(item.label)))) return undefined;
    const position = (page: PagePosition) => (entry.local?'local:':'reference:') + (page.physical ?? (page.section + ':' + page.label));
    const first = position(page), final = last ? position(last) : undefined;
    if (!group.references.some(item => item.page === first && item.finalPage === final)) {
      group.references.push({ label: page.label, ...(last && final && final !== first ? {final:last.label} : {}), page: first, ...(final===undefined?{}:{finalPage:final}) });
    }
  }
  if (!groups.size) return undefined;
  const separator = value(field, 'e') ?? (keyword === 'INDEX' ? ', ' : '\t');
  const ranges = value(field, 'g') ?? '–';
  const between = value(field, 'l') ?? ', ';
  const cross = value(field, 'k') ?? '. ';
  const heading = value(field, 'h');
  const output: string[] = [];
  if (keyword === 'TOA' && field.switches.has('h')) {
    const title = publicationCategories[(category ?? 1) - 1];
    if (!title) return undefined;
    output.push(title);
  }
  const ordered = [...groups.values()].sort((left, right) => {
    for (let index = 0; index < Math.max(left.entry.length, right.entry.length); index++) {
      const result = collator.compare(left.entry[index] ?? '', right.entry[index] ?? '');
      if (result) return result;
    }
    return 0;
  });
  let priorGroup: string | undefined, previous: string[] = [];
  const runIn = field.switches.has('r');
  for (const group of ordered) {
    const first = group.entry[0], last = group.entry.at(-1);
    if (first === undefined || last === undefined) continue;
    const initial = Array.from(first)[0]?.toLocaleUpperCase(options.locale);
    if (heading !== undefined && initial !== priorGroup) {
      output.push(heading.replace(/[aA]/u, initial ?? ''));
      priorGroup = initial;
    }
    const shared = group.entry.findIndex((name, index) => namesDiffer(name, previous[index]));
    const common = shared < 0 ? group.entry.length : shared;
    const parts = group.references.flatMap((item,i) => [i ? between : separator, item.label, ...(item.final ? [ranges,item.final] : [])]);
    if (group.crossReferences.length) parts.push(cross + group.crossReferences.join('; '));
    if (runIn) {
      const line = group.entry.slice(common).join(': ') + parts.join('');
      if (common) output[output.length - 1] += (common === previous.length ? ': ' : '; ') + line;
      else output.push(line);
    } else {
      const parents = group.entry.slice(common, -1);
      const emit = (depth:number, label:string, tail:string[]) => {
        const indent='  '.repeat(depth);
        output.push(indent+label+tail.join(''));
        if (keyword==='INDEX' && heading===undefined) options.indexRow?.({indent,label,suffix:tail});
      };
      for (const [index, parent] of parents.entries()) emit(common+index,parent,[]);
      emit(group.entry.length-1,last,parts);
    }
    previous = group.entry;
  }
  return output.join('\n');

  function namesDiffer(name: string, previous: string | undefined) {
    return previous === undefined || collator.compare(name, previous) !== 0;
  }
}
