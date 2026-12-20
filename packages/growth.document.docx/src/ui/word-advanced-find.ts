import { button, element, input } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type WordSearchSource = { id?: string; text: string; nodes: HTMLElement[]; editable?: boolean; runs?: { text: string; format: Fields }[] };
export type WordFindGroup = { story: string; paragraphs: WordSearchSource[] };
type FindEnd = { source: WordSearchSource; offset: number };
type WordFindOptions = {
  matchCase: boolean; wholeWord: boolean; format?: Fields; font?: string; prefix?: boolean; suffix?: boolean;
  exactWidth?: boolean; skipSpaces?: boolean; skipPunctuation?: boolean; wildcard?: boolean; selection?: boolean;
};
export type WordFindState = { query: string; index: number; direction: string; scope: string; expanded?:boolean; replacement?:string; options?: WordFindOptions };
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

// Keep both edges of every source grapheme. Combining marks may collapse
// under NFC, and a wildcard must never leave half of an emoji selected.
const graphemes = new Intl.Segmenter(undefined,{granularity:'grapheme'});
function comparable(value: string, options: WordFindOptions, pattern = false) {
  const starts:number[]=[], ends:number[]=[];
  let text='';
  for(const {segment:raw,index} of graphemes.segment(value)) {
    if(options.skipSpaces && /^[\p{Zs}\u200b]$/u.test(raw))continue;
    const ch=(!options.exactWidth && /^[\uff01-\uff5e\u3000]$/u.test(raw) ? raw.normalize('NFKC') : raw.normalize('NFC'));
    if(options.skipPunctuation && /^\p{P}$/u.test(ch) && !(pattern && options.wildcard && '?*[]-'.includes(ch)))continue;
    starts[text.length]=index;
    text+=ch;
    ends[text.length]=index+raw.length;
  }
  return {text,starts,ends};
}

function findExpression(needle: string, options: WordFindOptions) {
  // Wildcard mode disables the case checkbox but matches the pattern literally.
  const flags = options.wildcard || options.matchCase ? 'gu' : 'giu';
  if (!options.wildcard) return new RegExp(selectorEscape(needle), flags);
  let pattern = '', star = false;
  for (let i = 0; i < needle.length; i++) {
    const ch = needle[i]!;
    if (ch === '?') pattern += '[^\\n\\x00]';
    else if (ch === '*') {
      // A single bounded span prevents nested backtracking on long paragraphs.
      if (star) throw new RangeError(String(i + 1));
      star = true;
      pattern += i + 1 < needle.length ? '[^\\n\\x00]{0,256}?' : '[^\\n\\x00]{1,256}';
    } else if (ch === '[') {
      const end = needle.indexOf(']', i + 1);
      const values = needle.slice(i + 1, end);
      if (end <= i + 1 || /[\\\[\^\u0000]/u.test(values)) throw new RangeError(String(i + 1));
      try { new RegExp('[' + values + ']', 'u') } catch { throw new RangeError(String(i + 1)) }
      pattern += '[' + values + ']';
      i = end;
    } else if (ch === ']') throw new RangeError(String(i + 1));
    else pattern += selectorEscape(ch);
  }
  return new RegExp(pattern, flags);
}

export function wordFindMatches(groups: WordFindGroup[], query: string, options: WordFindOptions): WordFindHit[] {
  const needle = comparable(decodeWordFindQuery(query), options, true).text;
  if (!needle || needle.length > 1024) return [];
  const result: WordFindHit[] = [];
  const matcher = findExpression(needle, options);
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
    const normalized = comparable(content, options);
    for (const match of normalized.text.matchAll(matcher)) {
      const start = normalized.starts[match.index];
      const end = normalized.ends[match.index + match[0].length];
      if(!match[0].length || start===undefined || end===undefined) continue;
      if ((options.wholeWord || options.prefix) && matchedWord(content.slice(Math.max(0,start - 2), start).match(/.$/u)?.[0] ?? '')) continue;
      if ((options.wholeWord || options.suffix) && matchedWord(String.fromCodePoint(content.codePointAt(end) ?? 0))) continue;
      while (boundaries[index] && boundaries[index]!.end < start) index++;
      endIndex = Math.max(index, endIndex);
      while (boundaries[endIndex] && boundaries[endIndex]!.end < end) endIndex++;
      const first = boundaries[index];
      const last = boundaries[endIndex];
      if (!first || !last) continue;
      const startOffset = start - first.start;
      const endOffset = end - last.start;
      const simple = first === last;
      if (options.format || options.font) {
        // A paragraph mark has no separate run in the rendered text. Match it
        // against the preceding paragraph, never the first character after it.
        let accepted=true;
        for (let i=index;i<=endIndex;i++) {
          const row=boundaries[i]!;
          let from=Math.max(0,start-row.start);
          const to=Math.min(end,row.end)-row.start;
          if (from===to && i===endIndex) continue;
          if (from===to && to>0) from--;
          if ((options.format && !matchesFormat(row.source,from,to,options.format)) ||
              (options.font && !matchesFormat(row.source,from,to,{fontFamily:options.font}))) {
            accepted=false;
            break;
          }
        }
        if (!accepted) continue;
      }
      const raw = content.slice(start, end);
      const replace = simple && first.source.id && first.source.editable ? {
        paragraphId: first.source.id, startOffset, endOffset, expected: raw,
      } : undefined;
      result.push({ first: { source: first.source, offset: startOffset }, last: { source: last.source, offset: endOffset },
        story: group.story, result: displayMatch(raw), excerpt: displayMatch(content.slice(Math.max(0,start - 18), end + 25)), replace });
    }
  }
  return result;
}

export function openWordAdvancedFind(app: Workbench, host: HTMLElement, replace: boolean, source: {
  story: string;
  state?: WordFindState;
  revision?: () => number;
  compact?: boolean;
  locate?: () => {form: HTMLFormElement; load: () => void};
  startAtLocation?: boolean;
  hasSelection?: boolean;
  format?: Fields;
  search: (query: string, currentStory: boolean, options: WordFindOptions) => { revision: number; matches: WordFindHit[]; wrapAt?: number };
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
  const state = source.state ?? {query:'', index:-1, scope:'main', direction:'all'};
  const query = input(label(['查找内容', 'Find what']), state.query, 'search');
  const replacement = input(label(['替换为', 'Replace with']));
  replacement.value = state.replacement ?? '';
  query.dir = replacement.dir = 'auto';
  const formItem = (title: Caption, control: HTMLInputElement | HTMLSelectElement) => {
    const row = element('label','word-find-form-row');
    row.append(element('span','',label(title)),control);
    return row;
  };
  const scope = element('select');
  scope.setAttribute('aria-label',label(['查找范围','Look in']));
  scope.append(new Option(label(['正文','Main text']), 'main'), new Option(label(['当前区域','Current story']) + ' · ' + source.story, 'current'));
  if (source.hasSelection) scope.append(new Option(label(['选定区域','Selection']), 'selection'));
  scope.value = state.scope === 'selection' && !source.hasSelection ? 'main' : state.scope;
  const direction = element('select');
  direction.setAttribute('aria-label',label(['查找方向','Direction']));
  direction.append(new Option(label(['向下','Down']), 'down'),new Option(label(['向上','Up']), 'up'),new Option(label(['全部','All']), 'all'));
  direction.value = source.compact && replace && state.direction === 'all' ? 'down' : state.direction;
  state.direction = direction.value;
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
  const prefix = flag(['词首','Prefix']), suffix = flag(['词尾','Suffix']);
  const exactWidth = flag(['区分全半角','Match width']);
  const skipSpaces = flag(['忽略空格','Ignore spaces']), skipPunctuation = flag(['忽略标点','Ignore punctuation']);
  const wildcard = flag(['使用通配符','Wildcards']);
  const syntax = element('small','',label(['? 单字，* 最多 256 字（限一个），[a-z] 范围','? one character, * up to 256 (once), [a-z] range']));
  flags.append(syntax);
  const font = input(label(['查找字体','Find font']), state.options?.font ?? '');
  const special = element('select');
  special.setAttribute('aria-label', label(['特殊格式','Special']));
  for (const [id, zh, en] of [['','特殊格式','Special'],['^t','制表符','Tab'],['^l','手动换行符','Line break'],['^p','段落标记','Paragraph break']] as const) {
    special.append(new Option(label([zh,en]),id));
  }
  special.onchange = () => {
    query.setRangeText(special.value, query.selectionStart ?? query.value.length, query.selectionEnd ?? query.value.length, 'end');
    special.value = '';
    query.focus();
    query.dispatchEvent(new Event('input',{bubbles:true}));
  };
  for (const [key, control] of Object.entries({matchCase,wholeWord,prefix,suffix,exactWidth,skipSpaces,skipPunctuation,wildcard})) {
    control.checked = Boolean(state.options?.[key as keyof WordFindOptions]);
  }
  matchFormat.checked = !!state.options?.format && !matchFormat.disabled;
  if (source.compact && !state.options) exactWidth.checked=true;
  const dependencies = () => {
    const pattern = wildcard.checked;
    const noBoundary = pattern || !!source.compact && /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}?*]/u.test(query.value);
    // Turning wildcards off leaves the incompatible filters off as well.
    for (const control of [matchCase,exactWidth]) {
      control.disabled = pattern;
      if (pattern) control.checked = false;
    }
    wholeWord.disabled = noBoundary;
    if (noBoundary) wholeWord.checked = prefix.checked = suffix.checked = false;
    syntax.hidden = !pattern;
    const implied = !source.compact && wholeWord.checked;
    prefix.disabled = suffix.disabled = noBoundary || implied;
    prefix.title = suffix.title = implied ? label(['全字已包含词首和词尾','Whole words includes both boundaries']) : '';
  };
  dependencies();
  const advanced = element('details','word-find-more');
  advanced.append(element('summary','',label(['格式和特殊格式','Formatting and special characters'])),formItem(['字体','Font'],font),
    special, button(label(['清除格式','Clear formatting']), () => { font.value = ''; matchFormat.checked = false; refresh() }));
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
  const switchMode = button('', () => { replace = !replace; mode(); refresh() });
  const replacementRow = formItem(['替换为','Replace with'],replacement);
  const modes=element('div','word-settings-tabs');
  let locator: ReturnType<NonNullable<typeof source.locate>> | undefined;
  const showMode=(next:boolean)=>{
    if (replace!==next || dialog.hasAttribute('data-locating')) {
      dialog.removeAttribute('data-locating');
      if (locator) locator.form.hidden = true;
      locateTab.setAttribute('aria-pressed','false');
      replace=next;
      if (replace && direction.value === 'all') direction.value = 'down';
      mode();
      refresh();
    }
    (replace?replacement:query).focus();
  };
  const findTab=button(label(['查找','Find']),()=>showMode(false));
  const replaceTab=button(label(['替换','Replace']),()=>showMode(true));
  modes.append(findTab,replaceTab);
  const locateTab=button(label(['定位','Go to']),showLocation);
  locateTab.setAttribute('aria-pressed','false');
  if(source.locate) modes.append(locateTab);
  function showLocation() {
    if (!source.locate) return;
    clear();
    state.index=-1;
    dialog.setAttribute('data-locating','');
    findTab.setAttribute('aria-pressed','false');
    replaceTab.setAttribute('aria-pressed','false');
    locateTab.setAttribute('aria-pressed','true');
    if (!locator) {
      locator=source.locate();
      dialog.append(locator.form);
    }
    locator.form.hidden=false;
    locator.load();
  }
  function mode() {
    findTab.setAttribute('aria-pressed',String(!replace));
    replaceTab.setAttribute('aria-pressed',String(replace));
    replacementRow.hidden = !replace;
    const caption = label(replace || source.compact ? ['查找和替换','Find and replace'] : ['高级查找','Advanced find']);
    bar.querySelector('strong')!.textContent = caption;
    dialog.setAttribute('aria-label',caption);
    const action = label(replace ? ['预览替换范围','Preview replacements'] : ['查找','Find']);
    go.textContent = action;
    go.setAttribute('aria-label',action);
    switchMode.textContent = label(replace ? ['返回查找','Back to find'] : ['替换','Replace']);
    switchMode.setAttribute('aria-label',switchMode.textContent);
    if (replace) footer.append(one,all);
    else { one.remove(); all.remove() }
  }
  mode();
  if (source.compact) form.append(modes);
  else footer.append(switchMode);
  form.append(formItem(['查找','Find'], query));
  form.append(replacementRow);
  const scopeField=formItem(['范围','Scope'], scope), directionField=formItem(['方向','Direction'],direction);
  if(source.compact){
    const more=element('details','word-find-more');
    more.open = !!state.expanded;
    more.ontoggle = ()=>{state.expanded=more.open};
    more.append(element('summary','',label(['高级搜索','More options'])),scopeField,directionField,flags);
    form.append(more);
  } else form.append(scopeField,directionField,flags);
  form.append(advanced,footer,status,matches);
  dialog.append(bar, form);
  host.append(dialog);

  let revision = -1;
  let selected: WordFindHit | undefined;
  let current: WordFindHit[] = [];
  let pending = false;
  function activate(hit: WordFindHit): void {
    state.index = current.indexOf(hit);
    selected = hit;
    source.select(hit);
    one.disabled = pending || !hit.replace;
  }
  let wrapAt = -1;
  let summary = '';
  function move(step: number): void {
    if (pending || !current.length) return;
    const active = selected ? current.indexOf(selected) : step > 0 ? -1 : 0;
    const index = (active + step + current.length) % current.length;
    const wrapped = wrapAt >= 0 ? (step > 0 ? index===wrapAt%current.length : (index+1)%current.length===wrapAt%current.length)
      : selected && index!==active+step;
    status.textContent = summary + (wrapped ? ' · '+label(['已越过范围边界，循环查找','Reached the boundary, wrapping around']) : '');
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
      const reason = hit.replace ? '' : hit.first.source !== hit.last.source ? label(['跨段','Cross-paragraph']) : label(['只读','Read only']);
      row.replaceChildren(excerpt, element('small','',[hit.story,reason].filter(Boolean).join(' · ')));
      return row;
    });
    matches.replaceChildren(...buttons);
    if (start > 0) matches.prepend(button(label(['上100项','Previous 100 results']), () => render(start - 100), 'chevron-up'));
    if (start + 100 < current.length) matches.append(button(label(['下100项','Next 100 results']), () => render(start + 100), 'chevron-down'));
  }
  function options(): WordFindOptions {
    return { matchCase: matchCase.checked, wholeWord: !wholeWord.disabled && wholeWord.checked, prefix: !prefix.disabled && prefix.checked,
      suffix: !suffix.disabled && suffix.checked, font: font.value.trim(), skipSpaces: skipSpaces.checked, skipPunctuation: skipPunctuation.checked,
      wildcard: wildcard.checked, exactWidth: exactWidth.checked, selection: scope.value === 'selection', ...(matchFormat.checked ? {format: source.format} : {}) };
  }
  function refresh(): void {
    if (pending) return;
    dependencies();
    state.query = query.value;
    state.direction = direction.value;
    state.scope = scope.value;
    state.options = options();
    let response: ReturnType<typeof source.search>;
    try { response = source.search(query.value, scope.value === 'current', state.options) }
    catch (error) {
      if (!(error instanceof RangeError)) throw error;
      clear();
      status.textContent = label(['通配符错误，位置 ','Invalid wildcard at ']) + error.message;
      return;
    }
    current = response.matches;
    if (!current[state.index]) state.index = -1;
    revision = response.revision;
    wrapAt = response.wrapAt ?? -1;
    selected = current[state.index];
    render(Math.max(0,Math.floor(state.index / 100) * 100));
    const replaceable = current.filter(hit => hit.replace).length;
    status.textContent = current.length + ' ' + label(['处匹配','matches']) + (replace ? ' · ' + replaceable + ' ' +
      label(['处可替换','replaceable']) : '');
    const conditions:string[]=[];
    if (state.options.font) conditions.push(label(['字体 ','Font '])+state.options.font);
    if (state.options.format) conditions.push(label(['所选格式','Selected formatting']));
    if (/\^p/iu.test(query.value)) conditions.push(label(['段落标记','Paragraph break']));
    if (state.options.selection) conditions.push(label(['当前选区','Selection']));
    if (conditions.length) status.textContent+=' · '+conditions.join(' · ');
    if (replace && replaceable<current.length) status.textContent+=' · '+label(['将跳过 ','Will skip '])+(current.length-replaceable);
    if (!current.length && query.value) status.textContent+=' · '+label(['未找到匹配项','No matches found']);
    summary = status.textContent;
    status.dataset.wordFindCount = String(current.length);
    status.dataset.wordReplaceableCount = String(replaceable);
    previous.disabled = next.disabled = !current.length;
    one.disabled = !selected?.replace;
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
    if (source.revision && source.revision() !== revision) {
      const total=multiple ? current.length : 1;
      state.index=-1;
      refresh();
      status.textContent += ' · '+label(['原文已更改，已重新查找。已替换 0，跳过 ','Text changed. Results refreshed. Replaced 0, skipped '])+
        (total-ranges.length)+label(['，失败 ',', failed '])+ranges.length;
      return;
    }
    const value = decodeWordFindQuery(replacement.value);
    if (value.includes(paragraphBreak)) { app.alert(label(['如需分段，请在正文中按回车。', 'Use Enter in the document to insert a paragraph break.'])); return }
    const anchor = ranges[0]!;
    const nextHit = !multiple && selected && current.length > 1
      ? current[(current.indexOf(selected) + 1) % current.length] : undefined;
    const nextOffset = nextHit && nextHit.first.source.id === anchor.paragraphId && nextHit.first.offset >= anchor.endOffset
      ? nextHit.first.offset + value.length - (anchor.endOffset-anchor.startOffset) : nextHit?.first.offset;
    pending = true;
    previous.disabled = next.disabled = one.disabled = all.disabled = true;
    app.act(async () => {
      const total = multiple ? current.length : 1;
      let written = 0;
      try { await source.replace(revision, ranges, value); written = ranges.length }
      finally {
        pending = false;
        state.index = -1;
        if (dialog.open) {
          refresh();
          if (written && nextHit && nextHit.first.source.id) {
            const found = current.find(hit => hit.story === nextHit.story && hit.first.source.id === nextHit.first.source.id
              && hit.first.offset === nextOffset && hit.result === nextHit.result);
            if (found) {
              activate(found);
              render(Math.floor(state.index / 100) * 100);
              matches.querySelector('[aria-selected=true]')?.scrollIntoView({block:'nearest'});
            }
          }
          status.textContent += ' · ' + label(['已替换 ','Replaced ']) + written + label(['，跳过 ', ', skipped ']) +
            (total - ranges.length) + label(['，失败 ',', failed ']) + (ranges.length - written);
        }
      }
    });
  }
  form.addEventListener('submit', event => { event.preventDefault(); refresh() });
  form.addEventListener('input', event => {
    if (event.target === replacement) {state.replacement=replacement.value;return}
    if (event.target === special) return;
    state.index = -1;
    if (event instanceof InputEvent && event.isComposing) { clear(); return }
    refresh();
  });
  dialog.addEventListener('keydown', event => {
    if (event.key === 'Escape' && !event.isComposing) {
      // Closing a focused search field must not also clear the persisted query.
      event.preventDefault();
      event.stopPropagation();
      dialog.close();
    }
  });
  dialog.addEventListener('close', () => dialog.remove(), { once:true });
  dialog.show();
  if (source.startAtLocation && source.locate) { showLocation(); return dialog }
  if (query.value) refresh();
  query.focus();
  if(source.compact)query.select();
  return dialog;
}
