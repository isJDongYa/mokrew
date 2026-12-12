import { button, element, input } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

type WordSearchSource = { id?: string; text: string; nodes: HTMLElement[]; editable?: boolean; runs?: { text: string; format: Fields }[] };
export type WordFindGroup = { story: string; paragraphs: WordSearchSource[] };
type FindEnd = { source: WordSearchSource; offset: number };
type WordFindOptions = { matchCase: boolean; wholeWord: boolean; format?: Fields };
export type WordReplaceRange = { paragraphId: string; startOffset: number; endOffset: number; expected: string };
export type WordFindHit = { first: FindEnd; last: FindEnd; story: string; result: string; excerpt: string; replace?: WordReplaceRange };

const paragraphBreak = '\u0000';
export const decodeWordFindQuery = (value: string) => value.replace(/\^([tpl^])/giu, (_, key: string) => ({
  p: paragraphBreak, t: '\t', l: '\n', '^': '^',
})[key.toLowerCase()]!);
const matchedWord = (value: string) => /^[\p{L}\p{M}\p{N}_]$/u.test(value);
const selectorEscape = (value: string) => value.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
const displayMatch = (value: string) => value.replaceAll(paragraphBreak,' ¶ ').replace(/\t/gu,' ⇥ ').replace(/\n/gu,' ↵ ');

export function wordFindFormatting(runs: { text: string; format: Fields }[], start: number, end: number): Fields | undefined {
  let offset = 0;
  const available = runs.filter(run => {
    const startOfRun = offset;
    offset += run.text.length;
    return startOfRun < end && start < offset;
  }).map(run => run.format);
  if (!available.length) return undefined;
  const values: Fields = {};
  for (const key of ['fontFamily','fontSize','bold','italic','color','underlineStyle','styleId']) {
    const value = available[0]?.[key];
    if (value !== undefined && available.every(format => format[key] === value)) values[key] = value;
  }
  return Object.keys(values).length ? values : undefined;
}

function matchesFormat(source: WordSearchSource, start: number, end: number, format: Fields): boolean {
  const found = wordFindFormatting(source.runs ?? [], start, end);
  return Boolean(found && Object.keys(format).every(key => found[key] === format[key]));
}

export function wordFindMatches(groups: WordFindGroup[], query: string, options: WordFindOptions): WordFindHit[] {
  const needle = decodeWordFindQuery(query);
  if (!needle || needle.length > 1024) return [];
  const result: WordFindHit[] = [];
  const matcher = new RegExp(selectorEscape(needle), options.matchCase ? 'gu' : 'giu');
  for (const group of groups) {
    let cursor = 0;
    const boundaries = group.paragraphs.map(source => {
      const start = cursor;
      cursor += source.text.length + 1;
      return { source, start, end: cursor - 1 };
    });
    const content = group.paragraphs.map(source => source.text).join(paragraphBreak);
    let index = 0;
    let endIndex = 0;
    for (const match of content.matchAll(matcher)) {
      const start = match.index;
      const end = start + match[0].length;
      if (options.wholeWord
        && (matchedWord(content.slice(Math.max(0,start - 2), start).match(/.$/u)?.[0] ?? '')
          || matchedWord(String.fromCodePoint(content.codePointAt(end) ?? 0)))) continue;
      while (boundaries[index] && boundaries[index]!.end < start) index++;
      endIndex = Math.max(index, endIndex);
      while (boundaries[endIndex] && boundaries[endIndex]!.end < end) endIndex++;
      const first = boundaries[index];
      const last = boundaries[endIndex];
      if (!first || !last) continue;
      const startOffset = start - first.start;
      const endOffset = end - last.start;
      const simple = first === last;
      if (options.format && (!simple || !matchesFormat(first.source, startOffset, endOffset, options.format))) continue;
      const replace = simple && first.source.id && first.source.editable ? {
        paragraphId: first.source.id, startOffset, endOffset, expected: match[0],
      } : undefined;
      result.push({ first: { source: first.source, offset: startOffset }, last: { source: last.source, offset: endOffset },
        story: group.story, result: displayMatch(match[0]), excerpt: displayMatch(content.slice(Math.max(0,start - 18), end + 25)), replace });
    }
  }
  return result;
}

export function openWordAdvancedFind(app: Workbench, host: HTMLElement, replace: boolean, source: {
  story: string;
  format?: Fields;
  search: (query: string, currentStory: boolean, options: WordFindOptions) => { revision: number; matches: WordFindHit[] };
  clear: () => void;
  select: (hit: WordFindHit) => void;
  replace: (revision: number, ranges: WordReplaceRange[], replacement: string) => Promise<void>;
}): HTMLDialogElement {
  const label = (text: Caption) => officeLabel(app, text);
  const title = label(replace ? ['查找和替换', 'Find and replace'] : ['高级查找', 'Advanced find']);
  const dialog = element('dialog', 'word-advanced-find');
  dialog.setAttribute('aria-label', title);
  const bar = element('header', 'word-story-dialog-title');
  bar.append(element('strong','',title), button(label(['关闭', 'Close']), () => dialog.close(), 'x'));
  const form = element('form', 'word-advanced-form');
  const query = input(label(['查找内容', 'Find what']), '', 'search');
  const replacement = input(label(['替换为', 'Replace with']));
  query.dir = replacement.dir = 'auto';
  const formItem = (title: Caption, control: HTMLInputElement | HTMLSelectElement) => {
    const row = element('label','word-find-form-row');
    row.append(element('span','',label(title)),control);
    return row;
  };
  const scope = element('select');
  scope.setAttribute('aria-label',label(['查找范围','Look in']));
  scope.append(new Option(label(['正文','Main text']), 'main'), new Option(label(['当前 Story','Current story']) + ' · ' + source.story, 'current'));
  const flags = element('div','word-find-flags');
  const flag = (title: Caption) => {
    const checkbox = input(label(title),'','checkbox');
    flags.append(formItem(title, checkbox));
    return checkbox;
  };
  const matchCase = flag(['区分大小写','Match case']);
  const wholeWord = flag(['全字匹配','Whole words']);
  const matchFormat = flag(['所选格式','Selected formatting']);
  matchFormat.disabled = !source.format;
  const status = element('div','word-find-status');
  status.setAttribute('role','status');
  const matches = element('div','word-find-results');
  matches.setAttribute('role','listbox');
  matches.setAttribute('aria-label',label(['查找结果','Find results']));
  const go = button(label(replace ? ['预览替换范围','Preview replacements'] : ['查找','Find']), refresh, undefined, 'primary-button');
  const footer = element('div','word-find-actions');
  const one = button(label(['替换所选','Replace selected']), () => write(false));
  const all = button(label(['全部替换','Replace all']), () => write(true));
  const previous = button(label(['上一处匹配', 'Previous match']), () => move(-1), 'chevron-up');
  const next = button(label(['下一处匹配', 'Next match']), () => move(1), 'chevron-down');
  previous.disabled = next.disabled = true;
  one.disabled = all.disabled = true;
  footer.append(go, previous, next);
  if (replace) footer.append(one, all);
  form.append(formItem(['查找','Find'], query));
  if (replace) form.append(formItem(['替换为','Replace with'],replacement));
  form.append(formItem(['范围','Scope'], scope), flags, footer, status, matches);
  dialog.append(bar, form);
  host.append(dialog);

  let revision = -1;
  let selected: WordFindHit | undefined;
  let current: WordFindHit[] = [];
  let pending = false;
  function activate(hit: WordFindHit): void {
    selected = hit;
    source.select(hit);
    one.disabled = pending || !hit.replace;
  }
  function move(step: number): void {
    if (pending || !current.length) return;
    const active = selected ? current.indexOf(selected) : step > 0 ? -1 : 0;
    const index = (active + step + current.length) % current.length;
    activate(current[index]!);
    render(Math.floor(index / 100) * 100);
    matches.querySelector('[aria-selected=true]')?.scrollIntoView({ block: 'nearest' });
  }
  function render(start = 0): void {
    const buttons = current.slice(start, start + 100).map(hit => {
      const row = button(hit.excerpt, () => {
        activate(hit);
        for (const option of matches.querySelectorAll('[aria-selected=true]')) option.setAttribute('aria-selected','false');
        row.setAttribute('aria-selected','true');
      }, undefined, 'word-find-hit');
      row.setAttribute('role','option');
      row.setAttribute('aria-selected',String(hit === selected));
      row.dataset.wordFindResult = hit.result;
      row.dataset.wordFindReplaceable = String(Boolean(hit.replace));
      const excerpt = element('span', '', hit.excerpt);
      excerpt.dir = 'auto';
      row.replaceChildren(excerpt, element('small','',hit.story));
      return row;
    });
    matches.replaceChildren(...buttons);
    if (start > 0) matches.prepend(button(label(['上100项','Previous 100 results']), () => render(start - 100), 'chevron-up'));
    if (start + 100 < current.length) matches.append(button(label(['下100项','Next 100 results']), () => render(start + 100), 'chevron-down'));
  }
  function options(): WordFindOptions {
    return { matchCase: matchCase.checked, wholeWord: wholeWord.checked, ...(matchFormat.checked ? {format: source.format} : {}) };
  }
  function refresh(): void {
    if (pending) return;
    const response = source.search(query.value, scope.value === 'current', options());
    current = response.matches;
    revision = response.revision;
    selected = undefined;
    render();
    const replaceable = current.filter(hit => hit.replace).length;
    status.textContent = current.length + ' ' + label(['处匹配','matches']) + (replace ? ' · ' + replaceable + ' ' +
      label(['处可替换','replaceable']) : '');
    status.dataset.wordFindCount = String(current.length);
    status.dataset.wordReplaceableCount = String(replaceable);
    previous.disabled = next.disabled = !current.length;
    one.disabled = true;
    all.disabled = !replaceable;
  }
  function clear() {
    current = [];
    selected = undefined;
    source.clear();
    previous.disabled = next.disabled = true;
    one.disabled = all.disabled = true;
    matches.replaceChildren();
    status.replaceChildren();
    delete status.dataset.wordFindCount;
    delete status.dataset.wordReplaceableCount;
  }
  function write(multiple: boolean): void {
    if (pending) return;
    const ranges = (multiple ? current : selected ? [selected] : []).flatMap(hit => hit.replace ? [hit.replace] : []);
    if (!ranges.length) return;
    const value = decodeWordFindQuery(replacement.value);
    if (value.includes(paragraphBreak)) { app.alert(label(['如需分段，请在正文中按回车。', 'Use Enter in the document to insert a paragraph break.'])); return }
    pending = true;
    previous.disabled = next.disabled = one.disabled = all.disabled = true;
    app.act(async () => {
      try { await source.replace(revision, ranges, value) }
      finally { pending = false; if (dialog.open) refresh() }
    });
  }
  form.addEventListener('submit', event => { event.preventDefault(); refresh() });
  form.addEventListener('input', event => {
    if (event.target !== replacement) clear();
  });
  dialog.addEventListener('keydown', event => {
    if (event.key === 'Escape' && !event.isComposing) { event.stopPropagation(); dialog.close() }
  });
  dialog.addEventListener('close', () => dialog.remove(), { once:true });
  dialog.show();
  query.focus();
  return dialog;
}
