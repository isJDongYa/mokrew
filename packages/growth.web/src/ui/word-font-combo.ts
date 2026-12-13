import { button, element, icon, input } from './dom.js';
import type { Caption, OfficeOption, OfficeTools } from './office-ribbon.js';

import { officeFontAvailable, wordFontFamily, wordFontReplacement, type WordTypography } from './word-typography.js';

const fontAvailability = new Map<string, boolean>();
const recentFamilies: string[] = [];
let localFamilies: string[] | undefined;
async function discoverFonts(): Promise<string[]> {
  if (localFamilies) return localFamilies;
  const api = window as Window & { queryLocalFonts?: () => Promise<{ family: string }[]> };
  if (api.queryLocalFonts) {
    try {
      const fonts = await api.queryLocalFonts();
      if (fonts.length) return localFamilies = Array.from(new Set(fonts.map(font => font.family))).sort((a,b) => a.localeCompare(b));
    } catch { /* Use installed families that can be checked without enumerating the device. */ }
  }
  return localFamilies = ['PingFang SC','Hiragino Sans GB','Kaiti SC','Songti SC','STFangsong','STHeiti','STSong','STKaiti',
    'Noto Sans CJK SC','Noto Serif CJK SC','Microsoft YaHei','SimSun','FangSong','KaiTi','SimHei','Menlo','Monaco','Avenir',
    'Baskerville','Chalkboard','Didot','Garamond','Gill Sans','Helvetica Neue','Optima','Palatino','Tahoma','Trebuchet MS',
    'Verdana','Consolas','Segoe UI','Cambria Math'].filter(name => officeFontAvailable(name,fontAvailability));
}

// Word stores sizes as half-points. Keep names as input/display aliases only.
export const wordPointSizes = new Map<string, number>([
  ['初号', 42], ['小初', 36], ['一号', 26], ['小一', 24], ['二号', 22], ['小二', 18],
  ['三号', 16], ['小三', 15], ['四号', 14], ['小四', 12], ['五号', 10.5], ['小五', 9],
  ['六号', 7.5], ['小六', 6.5], ['七号', 5.5], ['八号', 5],
]);
export function wordSizeValue(value: string): number | undefined {
  const input = value.trim();
  if (wordPointSizes.has(input)) return wordPointSizes.get(input);
  if (!/^\d+(?:[.,]\d+)?\s*(?:pt|磅)?$/iu.test(input)) return;
  const n = Number(input.replace(/\s*(?:pt|磅)$/iu, '').replace(',', '.'));
  return n >= 1 && n <= 400 && Number.isInteger(n * 2) ? n : undefined;
}

export function wordFontCombo(tools: OfficeTools, caption: Caption, kind: 'family' | 'size', value: string,
  options: readonly OfficeOption[], change?: (value: string) => void, holdTarget?: () => (() => void) | undefined,
  previewOnPaper?: (value?: string) => void, typography?: WordTypography): HTMLElement {
  const label = tools.label(caption);
  const wrap = element('span', 'word-font-combo');
  const control = input(label, value);
  control.className = 'office-select';
  control.readOnly = true;
  control.disabled = !change;
  control.title = label;
  control.dataset.officeCommand = label;
  control.setAttribute('role', 'combobox');
  control.setAttribute('aria-haspopup', 'listbox');
  control.setAttribute('aria-expanded', 'false');
  const caret = icon('chevron-down');
  caret.classList.add('word-font-combo-caret');
  wrap.append(control, caret);
  const size = kind === 'size';
  const describeFont = (name: string) => {
    if (size || !name || name === tools.label(['混合', 'Mixed'])) return;
    if (typography?.embedded.has(name.toLowerCase())) return { source: 'embedded',
      hint: tools.label(['文档内嵌字体', 'Embedded in this document']) };
    if (!officeFontAvailable(name, typography?.availability ?? fontAvailability)) return { source: 'missing',
      hint: tools.label(['本机缺失', 'Missing locally']) + ' → ' + wordFontReplacement(name, typography) };
  };
  const annotate = (node: HTMLElement, name: string) => {
    const info = describeFont(name);
    if (!info) return;
    node.dataset.wordFontSource = info.source;
    node.title = name + ' · ' + info.hint;
    node.setAttribute('aria-description', info.hint);
  };
  annotate(control, value);
  if (size && tools.app.language.startsWith('zh')) {
    const named = [...wordPointSizes].map(([name, pt]) =>
      [String(pt), [name + '  ·  ' + pt + ' 磅', String(pt)]] as const);
    options = [...named, ...options.filter(([id]) => !named.some(item => item[0] === id))];
    const alias = [...wordPointSizes].find(([, pt]) => String(pt) === value)?.[0];
    if (alias) {
      control.value = alias;
      control.title = alias + ' · ' + value + ' 磅';
    }
  }
  const normalize = (text: string): string | undefined => {
    const candidate = text.trim();
    if (size) {
      return wordSizeValue(candidate)?.toString();
    }
    return candidate && candidate.length <= 255 && !/[\r\n\0]/u.test(candidate) ? candidate : undefined;
  };
  control.addEventListener('change', () => {
    const candidate = normalize(control.value);
    if (candidate !== undefined && candidate !== value) change?.(candidate);
  });
  const open = () => {
    if (!change || control.getAttribute('aria-expanded') === 'true') return;
    const release = holdTarget?.();
    const selection = control.ownerDocument.getSelection()?.toString().trim().slice(0, 42);
    const pane = element('div', 'menu word-font-combo-menu');
    const query = input(tools.label(size ? ['输入字号', 'Enter font size'] : ['筛选字体', 'Find a font']));
    query.placeholder = value || label;
    if (size) query.inputMode = 'decimal';
    const list = element('div', 'word-font-combo-options');
    list.id = 'word-font-combo-' + crypto.randomUUID();
    list.setAttribute('role', 'listbox');
    list.setAttribute('aria-label', label);
    query.setAttribute('aria-controls', list.id);
    control.setAttribute('aria-controls', list.id);
    query.setAttribute('role', 'combobox');
    query.setAttribute('aria-expanded', 'true');
    const preview = element('div', 'word-font-combo-preview', selection || value || label);
    preview.setAttribute('aria-hidden', 'true');
    const error = element('div', 'word-font-combo-error', tools.label(size
      ? ['输入中文字号或 1–400 磅，精确到半磅。', 'Enter 1–400 points in half-point increments.']
      : ['请输入有效的字体名称。', 'Enter a valid font name.']));
    error.hidden = true;
    error.id = list.id + '-error';
    error.setAttribute('role', 'status');
    const source = element('div', 'word-font-source');
    source.setAttribute('role', 'status');
    pane.append(query, list, preview, source, error);
    if (value && !options.some(option => option[0] === value) && normalize(value) === value && value !== tools.label(['混合', 'Mixed'])) {
      options = [[value, [value, value]], ...options];
    }
    let candidates = options;
    let matches: { value: string; element: HTMLButtonElement }[] = [];
    let active = -1;
    const paintPreview = (candidate?: string) => {
      const sample = normalize(candidate ?? '');
      if (size) preview.style.fontSize = sample ? Math.min(25, Number(sample)) + 'pt' : '';
      else preview.style.fontFamily = sample ? wordFontFamily(sample, typography) : '';
      preview.textContent = size ? selection || sample || value || label : '中文 Aa 123' + (selection ? ' · ' + selection : '');
      const info = sample && describeFont(sample);
      source.hidden = !info;
      source.textContent = info ? sample + ' · ' + info.hint : '';
      source.dataset.wordFontSource = info ? info.source : '';
    };
    const choose = (candidate: string) => {
      const next = normalize(candidate);
      if (next === undefined) {
        query.setAttribute('aria-invalid', 'true');
        query.setAttribute('aria-describedby', error.id);
        error.hidden = false;
        return;
      }
      if (!size && next !== value) {
        recentFamilies.splice(0, recentFamilies.length, next, ...recentFamilies.filter(item => item !== next).slice(0, 5));
      }
      control.value = next;
      tools.app.popups.close();
      if (control.isConnected && next !== value) change(next);
    };
    const point = (index: number, reveal: boolean) => {
      active = index;
      const next = matches[index];
      for (const [index, item] of matches.entries()) item.element.toggleAttribute('data-word-font-option-current', index === active);
      if (next) {
        query.setAttribute('aria-activedescendant', next.element.id);
        if (reveal) next.element.scrollIntoView({ block: 'nearest' });
      } else query.removeAttribute('aria-activedescendant');
      paintPreview(next?.value || value);
      previewOnPaper?.(reveal ? next?.value : undefined);
    };
    const filter = (preserve?: string) => {
      const search = query.value.trim().toLocaleLowerCase();
      const items = candidates.filter(([item, name]) => item.toLocaleLowerCase().includes(search)
        || tools.label(name).toLocaleLowerCase().includes(search));
      matches = items.map(([value, caption], index) => {
        const option = button(tools.label(caption), () => choose(value), undefined, 'word-font-combo-option');
        option.id = list.id + '-' + index;
        if (!size && (typography?.families.has(value.toLowerCase()) || value === control.value)) annotate(option, value);
        option.tabIndex = -1;
        option.setAttribute('role', 'option');
        option.setAttribute('aria-selected', String(normalize(control.value) === value));
        option.addEventListener('pointerdown', event => event.preventDefault());
        option.addEventListener('pointerenter', () => { paintPreview(value); previewOnPaper?.(value) });
        option.addEventListener('pointerleave', () => { paintPreview(matches[active]?.value || control.value); previewOnPaper?.(matches[active]?.value !== control.value ? matches[active]?.value : undefined) });
        return { value, element: option };
      });
      query.removeAttribute('aria-invalid');
      query.removeAttribute('aria-describedby');
      error.hidden = true;
      list.replaceChildren(...matches.map(item => item.element));
      const selected = preserve ?? (search ? undefined : normalize(control.value));
      point(matches.findIndex(item => item.value === selected), Boolean(preserve));
    };
    query.addEventListener('input', () => { if (!query.hasAttribute('data-composing')) filter() });
    query.addEventListener('compositionstart', () => { query.dataset.composing = '' });
    query.addEventListener('compositionend', () => { delete query.dataset.composing; filter() });
    query.addEventListener('keydown', event => {
      if (event.isComposing) return;
      if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
        event.preventDefault();
        if (matches.length) point(Math.max(0, Math.min(matches.length - 1, active + (event.key === 'ArrowUp' ? -1 : 1))), true);
      } else if (event.key === 'Enter') {
        event.preventDefault();
        event.stopPropagation();
        choose(matches[active]?.value || query.value || value);
      }
    });
    filter();
    control.setAttribute('aria-expanded', 'true');
    tools.app.popups.toolbar(() => wrap.isConnected ? wrap.getBoundingClientRect() : undefined, pane, () => {
      control.setAttribute('aria-expanded', 'false');
      control.removeAttribute('aria-controls');
      previewOnPaper?.();
      release?.();
    }, wrap);
    query.focus({ preventScroll: true });
    if (!size) void discoverFonts().then(fonts => {
      if (!pane.isConnected) return;
      const keep = query.value ? matches[active]?.value : undefined;
      const seen = new Set<string>();
      const extras = (names: string[]) => names.map(name => [name, [name, name]] as const);
      candidates = [...extras(recentFamilies), ...options, ...extras(fonts)].filter(([name]) => {
        const key = name.toLocaleLowerCase();
        if (seen.has(key)) return false;
        seen.add(key);
        return true;
      });
      if (!query.hasAttribute('data-composing')) filter(keep);
    });
  };
  control.addEventListener('pointerdown', event => { if (event.pointerType === 'mouse') event.preventDefault() });
  control.addEventListener('click', open);
  control.addEventListener('keydown', event => {
    if (event.isComposing || !['ArrowDown', ' ', 'Enter'].includes(event.key)) return;
    event.preventDefault();
    open();
  });
  return wrap;
}
