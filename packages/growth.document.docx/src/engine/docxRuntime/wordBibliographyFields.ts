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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import type { BibliographySource, WordBibliography, WordBibliographyStyle } from './wordBibliography.js';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';

type CitationReference = { tag: string; switches: Map<string, string | true> };
const citationValueSwitches = ['f', 'l', 'm', 'p', 's', 'v'];
const citationBooleanSwitches = new Set(['n', 't', 'y']);
const wordResultFormatSwitch = '*';
const bibliographyValueSwitches = ['l', 'm'];
const bibliographyOptionalSwitches = ['f'];
const EnglishLocale = /^(?:1033|en(?:-us)?)$/iu;
const supportedSources = new Set(['Book', 'JournalArticle']);

type SourceSelection = { tag: string; pages?: string };

function sourceTag(tag: unknown): string {
  if (typeof tag !== 'string' || !tag.trim() || tag.length > 255 || /[\u0000-\u001f]/u.test(tag))
    throw new TypeError('A DOCX citation requires a source tag');
  return tag;
}

export function citationInstruction(selections: SourceSelection[]): string {
  if (!isList(selections) || !selections.length) throw new TypeError('Select a citation source');
  const references = new Map<string,string>();
  for (const item of selections) {
    const tag = sourceTag(item?.tag);
    if (item.pages !== undefined && (typeof item.pages !== 'string' || item.pages.length > 255 || /[\u0000-\u001f]/u.test(item.pages)))
      throw new TypeError('Invalid citation page locator');
    const pages = item.pages?.trim() ?? '';
    if (references.has(tag) && references.get(tag) !== pages) throw new Error('Specify the page range once for each source');
    references.set(tag, pages);
  }
  return 'CITATION ' + [...references].map(([tag, pages]) =>
    JSON.stringify(tag) + (pages ? ' \\p ' + JSON.stringify(pages) : '')).join(' \\m ');
}

export function bibliographyInstruction(tags?: string[]): string {
  if (tags === undefined) return 'BIBLIOGRAPHY';
  if (!isList(tags) || !tags.length) throw new TypeError('Select a bibliography source');
  return 'BIBLIOGRAPHY' + [...new Set(tags)].map(tag => ' \\m ' + JSON.stringify(sourceTag(tag))).join('');
}

function citationReferences(instruction: string): CitationReference[] | undefined {
  const field = parseWordFieldInstruction(instruction, citationValueSwitches);
  if (field?.command !== 'CITATION' || field.args.length !== 1 || !field.args[0]) return undefined;
  const refs: CitationReference[] = [{ tag: field.args[0], switches: new Map<string, string | true>() }];
  for (const { key, value } of field.orderedSwitches) {
    if (key === 'm' && typeof value === 'string' && value) refs.push({ tag: value, switches: new Map<string, string | true>() });
    else if (key !== 'm' && (citationValueSwitches.includes(key) || citationBooleanSwitches.has(key))) itemAt(refs, refs.length - 1).switches.set(key, value);
    else if (key !== wordResultFormatSwitch) return undefined;
  }
  return refs;
}

export function wordBibliographicSourceTags(instruction: string): string[] | undefined {
  if (/^CITATION(?:\s|$)/iu.test(instruction)) return citationReferences(instruction)?.map(item => item.tag);
  if (!/^BIBLIOGRAPHY(?:\s|$)/iu.test(instruction)) return undefined;
  const field = parseWordFieldInstruction(instruction, bibliographyValueSwitches, bibliographyOptionalSwitches);
  return field?.orderedSwitches.flatMap(({ key, value }) => key === 'm' && typeof value === 'string' ? [value] : []);
}

function supportedLocale(value: string | true | undefined): boolean {
  return value === undefined || value === true || EnglishLocale.test(value);
}

function citationText(ref: CitationReference, source: BibliographySource, style: WordBibliographyStyle): string | undefined {
  const { switches } = ref;
  if (!supportedLocale(source.locale ?? switches.get('l'))) return undefined;
  const names = source.authors.map(author => author.last ?? author.first ?? '').filter(Boolean);
  const name = source.corporateAuthor ?? (names.length > 2 ? names[0] + ' et al.'
    : names.join(style === 'APA' ? ' & ' : ' and '));
  const title = source.values.ShortTitle ?? source.title;
  if (!name && !title) return undefined;
  if (switches.has('n') && switches.has('t') && (switches.has('y') || style === 'MLA') && !switches.has('p') && !switches.has('v')) {
    return undefined;
  }
  const prefix = switches.get('f'), suffix = switches.get('s'), volume = switches.get('v'), page = switches.get('p');
  const showTitle = !switches.has('t') && (!name || switches.has('n'));
  const label = showTitle ? title : switches.has('n') ? undefined : name;
  const year = style === 'APA' && !switches.has('y') ? source.year ?? 'n.d.' : undefined;
  const isPageRange = typeof page === 'string' && /[-–,]/u.test(page);
  const locator = typeof page === 'string' ? (style === 'APA' ? (isPageRange ? 'pp. ' : 'p. ') : '') + page : undefined;
  const location = typeof volume === 'string' ? 'vol. ' + volume : undefined;
  const body = [label, year, location, locator].filter(Boolean).join(style === 'APA' ? ', ' : ' ');
  if (!body) return undefined;
  return [prefix, body, suffix].filter((item): item is string => typeof item === 'string' && Boolean(item)).join(' ');
}

function joinAuthorNames(source: BibliographySource, style: WordBibliographyStyle): string {
  if (source.corporateAuthor) return source.corporateAuthor;
  const names = source.authors.map(({ first, middle, last }, index) => {
    if (style === 'MLA') {
      const given = [first, middle].filter(Boolean).join(' ');
      return index === 0 && last ? [last, given].filter(Boolean).join(', ') : [given, last].filter(Boolean).join(' ');
    }
    const initials = [first, middle].flatMap(part => part?.split(/\s+/u).map(value => Array.from(value)[0] + '.') ?? []).join(' ');
    return [last, initials].filter(Boolean).join(', ');
  });
  if (!names.length) return '';
  if (style === 'MLA') return names.length > 2 ? names[0] + ', et al.' : names.join(', and ');
  if (names.length === 1) return itemAt(names, 0);
  return names.slice(0, -1).join(', ') + ', & ' + names.at(-1);
}

function period(text: string): string {
  return /[.!?]$/u.test(text) ? text : text + '.';
}

function bibliographyText(source: BibliographySource, style: WordBibliographyStyle): string | undefined {
  if (!source.title || !supportedSources.has(source.type ?? '') || !supportedLocale(source.locale)) return undefined;
  const names = joinAuthorNames(source, style);
  const { City, Publisher, JournalName, Volume, Issue, Pages, Edition } = source.values;
  if (style === 'APA') {
    const authorAndDate = [names && period(names), '(' + (source.year ?? 'n.d.') + ').'].filter(Boolean);
    if (source.type === 'Book') {
      const publication = City && Publisher ? City + ': ' + Publisher : Publisher;
      return [...authorAndDate, period(source.title + (Edition ? ' (' + Edition + ')' : '')), publication && period(publication)].filter(Boolean).join(' ');
    }
    const issue = Volume ? Volume + (Issue ? '(' + Issue + ')' : '') : undefined;
    const journal = [JournalName, issue, Pages].filter(Boolean).join(', ');
    return [...authorAndDate, period(source.title), journal && period(journal)].filter(Boolean).join(' ');
  }
  if (source.type === 'Book') {
    const publication = [Edition, Publisher, source.year].filter(Boolean).join(', ');
    return [names && period(names), period(source.title), publication && period(publication)].filter(Boolean).join(' ');
  }
  const publication = [JournalName, Volume && 'vol. ' + Volume, Issue && 'no. ' + Issue,
    source.year, Pages && 'pp. ' + Pages].filter(Boolean).join(', ');
  return [names && period(names), '“' + period(source.title) + '”', publication && period(publication)].filter(Boolean).join(' ');
}

export function evaluateWordBibliography(
  model: WordBibliography | undefined, instruction: string, style = model?.style,
): string | undefined {
  if (!model || !style) return undefined;
  const sources = new Map(model.sources.map(source => [source.tag, source]));
  for (const tag of model.ambiguousTags) sources.delete(tag);
  if (/^CITATION(?:\s|$)/iu.test(instruction)) {
    const references = citationReferences(instruction);
    if (!references) return undefined;
    const results = references.map(reference => {
      const source = sources.get(reference.tag);
      return source && citationText(reference, source, style);
    });
    return results.every(Boolean) ? '(' + results.join('; ') + ')' : undefined;
  }
  const field = parseWordFieldInstruction(instruction, bibliographyValueSwitches, bibliographyOptionalSwitches);
  if (field?.command !== 'BIBLIOGRAPHY' || field.args.length
    || field.orderedSwitches.some(({ key }) => key !== wordResultFormatSwitch && !bibliographyValueSwitches.includes(key)
      && !bibliographyOptionalSwitches.includes(key))) return undefined;
  const locale = field.switches.get('f')?.at(-1);
  if (!supportedLocale(typeof locale === 'string' ? locale : field.switches.get('l')?.at(-1))) return undefined;
  const tags = field.switches.get('m');
  if (!tags && model.ambiguousTags.length) return undefined;
  const selected = tags ? [...new Set(tags)].map(tag => typeof tag === 'string' ? sources.get(tag) : undefined) : [...sources.values()];
  if (!selected.length || selected.some(source => !source)) return undefined;
  const collator = new Intl.Collator('en-US', { sensitivity: 'base', numeric: true });
  const sortName = (source: BibliographySource) => source.corporateAuthor ?? source.authors[0]?.last ?? source.title ?? source.tag;
  const items = (selected as BibliographySource[]).sort((left, right) => collator.compare(sortName(left), sortName(right))
    || collator.compare(left.year ?? '', right.year ?? '') || collator.compare(left.title ?? '', right.title ?? ''))
    .map(source => bibliographyText(source, style));
  return items.every(Boolean) ? items.join('\n') : undefined;
}
