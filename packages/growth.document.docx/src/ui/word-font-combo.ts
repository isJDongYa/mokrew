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
import type { WordTools } from './word-tools.js';
import { optionalField } from '@mokrew/contracts/field-values';
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { officeFontAvailable, officeFontFamily, type OfficeTypography } from '@mokrew/document/ui/office-typography';
import { missingWordFonts, wordFontReplacement } from './word-typography.js';
import { fontSearchKeys, readPinnedFonts, writePinnedFonts } from './word-font-search.js';
import { wordFontSets } from './word-font-sets.js';

const fontAvailability = new Map<string, boolean>();
const recentFamilies: string[] = [];
type FontFaceFormat = {bold:boolean;italic:boolean};
export type WordThemeFontChoice = {
  name:string; label:string; slot:string; selected:boolean; apply:()=>void;
};
const localFaces = new Map<string,Set<number>>();
const familyKey = (name: string) => name.trim().normalize('NFKC').toLowerCase();
let localFamilies: string[] | undefined;
export async function discoverWordFonts(): Promise<string[]> {
  if (localFamilies) return localFamilies;
  const api: Window & { queryLocalFonts?(): Promise<{family:string;style?:string}[]> } = window;
  if (api.queryLocalFonts) {
    try {
      const fonts = await api.queryLocalFonts();
      for(const {family,style} of fonts) {
        // These are the four faces represented by Word's b and i switches.
        // Do not map a light or condensed face to a different weight.
        const name=familyKey(style ?? '').replace(/[-\s]/gu,'');
        const code=/^(regular|normal|roman|book|常规体?|標準體)$/u.test(name)?0:
          /^(italic|oblique|斜体)$/u.test(name)?1:/^(bold|粗体)$/u.test(name)?2:
          /^(bolditalic|boldoblique|粗斜体)$/u.test(name)?3:undefined;
        if(code===undefined)continue;
        const key=familyKey(family);
        const faces=localFaces.get(key)??new Set<number>();
        faces.add(code);
        localFaces.set(key,faces);
      }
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
  return n >= 1 && n <= 1638 && Number.isInteger(n * 2) ? n : undefined;
}

export function wordSizeLimit(tools: WordTools, restore?: () => void): void {
  tools.app.popups.closeAll();
  const dialog=element('dialog','archive-confirmation word-size-limit');
  const message=tools.label(['请指定字号在 1 和 1638 之间。','Enter a font size between 1 and 1638 points.']);
  dialog.setAttribute('role','alertdialog');
  dialog.setAttribute('aria-label',message);
  const actions=element('div','actions');
  const ok=button(tools.label(['确定','OK']),()=>dialog.close(),undefined,'primary');
  ok.autofocus=true;
  actions.append(ok);
  dialog.append(element('h2','',message),actions);
  dialog.addEventListener('close',()=>{ dialog.remove(); restore?.() },{once:true});
  dialog.addEventListener('keydown',event=>event.stopPropagation());
  (document.fullscreenElement ?? document.body).append(dialog);
  dialog.showModal();
}

export function wordFontCombo(tools: WordTools, caption: Caption, kind: 'family' | 'size', value: string,
  options: readonly OfficeOption[], change?: (value: string, face?:FontFaceFormat) => void, holdTarget?: () => ((() => void) & { isCurrent?: () => boolean }) | undefined,
  previewOnPaper?: (value?: string) => void, typography?: OfficeTypography, themeFonts:WordThemeFontChoice[]=[]): HTMLElement {
  const label = tools.label(caption);
  const wrap = element('span', 'word-font-combo');
  const control = input(label, value);
  control.className = 'office-select';
  control.readOnly = true;
  control.disabled = !change;
  control.title = kind==='family' && value ? value : label;
  if(kind==='family')control.addEventListener('blur',()=>{control.scrollLeft=0});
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
    return undefined;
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
    // The point list follows the aliases. The menu and the A+/A− buttons
    // have distinct progressions (e.g. 28 goes to 36 here and 30 on A+).
    const points = [5,5.5,6.5,7.5,8,9,10,10.5,11,12,14,16,18,20,22,26,28,36,48,56,72];
    options = [...named, ...points.map(n => [String(n), [String(n), String(n)]] as const)];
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
    let release = holdTarget?.();
    const selection = control.ownerDocument.getSelection()?.toString().trim().slice(0, 42);
    const pane = element('div', 'menu word-font-combo-menu');
    const query = input(tools.label(size ? ['输入字号', 'Enter font size'] : ['筛选字体', 'Find a font']));
    query.placeholder = size ? value || label : tools.label(['输入字体的首字母或全拼', 'Enter a font name or initials']);
    if (size) query.inputMode = 'decimal';
    else {
      query.autocomplete = 'off';
      query.setAttribute('aria-autocomplete', 'both');
    }
    const list = element('div', 'word-font-combo-options');
    list.id = 'word-font-combo-' + crypto.randomUUID();
    list.setAttribute('role', 'listbox');
    list.setAttribute('aria-label', label);
    query.setAttribute('aria-controls', list.id);
    const ribbon = wrap.closest('.document-ribbon');
    let trigger = control;
    const expanded = (on:boolean) => {
      trigger.setAttribute('aria-expanded',String(on));
      if (on) trigger.setAttribute('aria-controls',list.id);
      else trigger.removeAttribute('aria-controls');
    };
    query.setAttribute('role', 'combobox');
    query.setAttribute('aria-expanded', 'true');
    const preview = element('div', 'word-font-combo-preview', selection || value || label);
    preview.setAttribute('aria-hidden', 'true');
    const maxSamplePt = 25;
    if (size) {
      // Reserve one line at the largest sample size so changing the active
      // option cannot clip the glyphs or move the menu under the pointer.
      preview.style.lineHeight = maxSamplePt * 1.4 + 'pt';
      preview.style.flexShrink = '0';
    }
    const error = element('div', 'word-font-combo-error', tools.label(size
      ? ['输入中文字号或 1–1638 磅，精确到半磅。', 'Enter 1–1638 points in half-point increments.']
      : ['请输入有效的字体名称。', 'Enter a valid font name.']));
    error.hidden = true;
    error.id = list.id + '-error';
    error.setAttribute('role', 'status');
    const source = element('div', 'word-font-source');
    source.setAttribute('role', 'status');
    const custom = button('', () => choose(query.value), undefined, 'word-font-custom');
    custom.hidden = true;
    custom.addEventListener('pointerdown', event => event.preventDefault());
    pane.append(query);
    const pins = size ? [] : readPinnedFonts();
    const lookup = new Map<string,string[]>();
    const missing = size ? [] : missingWordFonts(typography);
    const actions = element('div','word-font-filters');
    const help = element('div','word-font-help',tools.label([
      '输入字体名、拼音首字母或全拼。用 ↑ ↓ 预览，回车应用，Esc 取消。本机可用只列出已安装的字体。',
      'Search by name, initials or pinyin. Preview with ↑ ↓, press Enter to apply or Esc to cancel. Local lists installed fonts only.',
    ]));
    help.hidden = true;
    let localOnly = false;
    const positions = [0,0];
    const switchList = (local:boolean) => {
      if (localOnly !== local) {
        positions[Number(localOnly)] = list.scrollTop;
        localOnly = local;
        filter();
        list.scrollTop = positions[Number(localOnly)] ?? 0;
      }
      query.focus({preventScroll:true});
    };
    const all = button(tools.label(['全部','All']),()=>switchList(false));
    const available = button(tools.label(['本机可用','Installed']),()=>switchList(true));
    const pin = button('',()=>{
      const name=matches[active]?.value;
      if(!name)return;
      const i=pins.findIndex(n=>familyKey(n)===familyKey(name));
      if(i<0)pins.unshift(name);
      else pins.splice(i,1);
      writePinnedFonts(pins);
      collect(localFamilies ?? []);
      filter(name);
      query.focus({preventScroll:true});
    });
    const explain = button('?',()=>{
      help.hidden = !help.hidden;
      explain.setAttribute('aria-expanded',String(!help.hidden));
      query.focus({preventScroll:true});
    });
    explain.setAttribute('aria-label',tools.label(['字体帮助','Font help']));
    explain.setAttribute('aria-expanded','false');
    if(!size){
      pane.classList.add('word-font-picker');
      if(missing.length){
        const details = element('details','word-font-missing');
        const title = tools.label(['文档中缺失 '+missing.length+' 个字体','Missing fonts in document: '+missing.length]);
        details.append(element('summary','',title));
        for (const name of missing) details.append(element('div','',name+' → '+wordFontReplacement(name,typography)));
        pane.append(details);
      }
      const sets=wordFontSets(tools,list,query,value,selection??'',typography,name=>choose(name),name=>{
        paintPreview(name??value);
        previewOnPaper?.(name);
      });
      actions.append(all,available,pin,sets.trigger,explain);
      pane.append(actions,help,sets.tip,sets.panel);
    }
    pane.append(list,preview,source,error);
    if (!size) pane.append(custom);
    if (!size && value && !options.some(option => option[0] === value) && normalize(value) === value && value !== tools.label(['混合', 'Mixed'])) {
      options = [[value, [value, value]], ...options];
    }
    let candidates = options;
    const groups = new Map<string, string>();
    const collect = (installed: string[]) => {
      const choices: OfficeOption[] = [];
      const add = (label: Caption, names: readonly string[]) => {
        for (const name of names) {
          const key = familyKey(name);
          if (!key || groups.has(key)) continue;
          groups.set(key, tools.label(label));
          choices.push([name, [name, name]]);
        }
      };
      groups.clear();
      add(['置顶字体', 'Pinned fonts'], pins);
      add(['最近使用', 'Recently used'], recentFamilies);
      add(['已用字体', 'Used in this document'], [...(typography?.used ?? [])]);
      add(['文档与常用字体', 'Document and common fonts'], options.map(([family]) => family));
      add(['本机字体', 'Local fonts'], installed);
      candidates = choices;
    };
    if (!size) collect(localFamilies ?? []);
    let matches: { value: string; element: HTMLButtonElement; theme?:WordThemeFontChoice }[] = [];
    let active = -1;
    const paintPreview = (candidate?: string) => {
      const sample = normalize(candidate ?? '');
      if (size) preview.style.fontSize = sample ? Math.min(maxSamplePt, Number(sample)) + 'pt' : '';
      else preview.style.fontFamily = sample ? officeFontFamily(sample, typography) : '';
      preview.textContent = size ? selection || sample || value || label : '中文 Aa 123' + (selection ? ' · ' + selection : '');
      const info = sample && describeFont(sample);
      source.hidden = !info;
      source.textContent = info ? sample + ' · ' + info.hint : '';
      source.dataset.wordFontSource = info ? info.source : '';
    };
    const choose = (candidate: string,face?:FontFaceFormat,theme?:WordThemeFontChoice) => {
      const next = normalize(candidate);
      if (next === undefined) {
        const points = candidate.trim().replace(/\s*(?:pt|磅)$/iu,'').replace(',','.');
        if (size && /^-?\d+(?:\.\d+)?$/u.test(points) && (Number(points)<1 || Number(points)>1638)) {
          // Keep the paper range until the modal releases focus. Closing
          // the option popup alone cannot focus an inert editor.
          const restore = release;
          release = undefined;
          wordSizeLimit(tools, restore);
          return;
        }
        query.setAttribute('aria-invalid', 'true');
        query.setAttribute('aria-describedby', error.id);
        error.hidden = false;
        return;
      }
      if (!size && !theme && next !== value) {
        recentFamilies.splice(0, recentFamilies.length, next,
          ...recentFamilies.filter(item => familyKey(item) !== familyKey(next)).slice(0, 5));
      }
      // Finishing composition can repaint the ribbon while this menu still
      // owns its range. Validate the editing target before releasing it.
      const current = release?.isCurrent?.() ?? control.isConnected;
      trigger.value = next;
      tools.app.popups.close();
      if (!current) return;
      if (theme) theme.apply();
      else if (next !== value || face || themeFonts.some(item=>item.selected)) change(next,face);
    };
    const point = (index: number, reveal: boolean) => {
      active = index;
      const next = matches[index];
      if(!size){
        const pinned = !!next && pins.some(name=>familyKey(name)===familyKey(next.value));
        pin.disabled = !next || !!next.theme;
        pin.textContent = tools.label(pinned ? ['取消置顶','Unpin'] : ['置顶','Pin']);
        pin.setAttribute('aria-label',pin.textContent);
        pin.title = next?.value ?? '';
        pin.setAttribute('aria-pressed',String(pinned));
      }
      for (const [index, item] of matches.entries()) item.element.toggleAttribute('data-word-font-option-current', index === active);
      if (next) {
        query.setAttribute('aria-activedescendant', next.element.id);
        if (reveal) next.element.scrollIntoView({ block: 'nearest' });
      } else query.removeAttribute('aria-activedescendant');
      paintPreview(next?.value || value);
      previewOnPaper?.(reveal && !next?.theme ? next?.value : undefined);
    };
    const filter = (preserve?: string, complete = false) => {
      const search = familyKey(query.value);
      all.setAttribute('aria-pressed',String(!localOnly));
      available.setAttribute('aria-pressed',String(localOnly));
      const installed = localOnly ? new Set(localFamilies?.map(familyKey)) : undefined;
      const term = search.replace(/[._\s-]+/gu,'');
      const items = candidates.filter(([item, name]) => {
        if(installed && !installed.has(familyKey(item)) && !officeFontAvailable(item,typography?.availability ?? fontAvailability))return false;
        if(familyKey(item).includes(search) || familyKey(tools.label(name)).includes(search))return true;
        if(size || !term)return false;
        if(!lookup.has(item))lookup.set(item,fontSearchKeys(item));
        return lookup.get(item)?.some(key=>key.includes(term)) ?? false;
      });
      const themes = !localOnly && !search ? themeFonts : [];
      // Identical display names can represent distinct heading/body bindings.
      const themeStart = themes.length ? items.findIndex(([name])=>!pins.includes(name)&&!recentFamilies.includes(name)) : -1;
      const offset = themeStart<0 ? items.length : themeStart;
      items.splice(offset,0,...themes.map(font=>[font.name,[font.label,font.label]] as const));
      const themeAt=(i:number)=>themes[i-offset];
      // A run may inherit an East Asian theme slot while the caret is in
      // explicit Latin text. Keep the preview on the script shown in the box.
      const selectedTheme=themes.findIndex(item=>item.selected && familyKey(item.name)===familyKey(value));
      const selectedIndex = selectedTheme>=0 ? offset+selectedTheme : items.findIndex(([id],i) => !themeAt(i) &&
        (size ? id === normalize(control.value) : familyKey(id) === familyKey(value)));
      const exact = !size && search ? items.find(([id]) => familyKey(id) === search)?.[0] : undefined;
      const suggestion = !size && complete && search && !exact
        ? items.find(([id]) => familyKey(id).startsWith(search))?.[0] : undefined;
      if (suggestion && suggestion.length > query.value.length && query.selectionStart === query.value.length) {
        const at = query.value.length;
        query.value = suggestion;
        query.setSelectionRange(at, suggestion.length);
      }
      matches = items.map(([value, caption], index) => {
        const theme=themeAt(index);
        const option = button(tools.label(caption), () => choose(value,undefined,theme), undefined, 'word-font-combo-option');
        if(theme)option.dataset.wordFontTheme=theme.slot;
        option.id = list.id + '-' + index;
        if(!size){
          option.style.fontFamily=officeFontFamily(value,typography);
          option.title=tools.label(caption);
        }
        if (!size && (typography?.families.has(value.toLowerCase()) || value === control.value)) annotate(option, value);
        option.tabIndex = -1;
        option.setAttribute('role', 'option');
        option.setAttribute('aria-selected', String(index === selectedIndex));
        option.addEventListener('pointerdown', event => event.preventDefault());
        option.addEventListener('pointerenter', () => { paintPreview(value); previewOnPaper?.(theme?undefined:value) });
        option.addEventListener('pointerleave', () => {
          paintPreview(matches[active]?.value || control.value);
          previewOnPaper?.(size && matches[active]?.value !== control.value ? matches[active]?.value : undefined);
        });
        return { value, element: option, ...optionalField('theme', theme) };
      });
      query.removeAttribute('aria-invalid');
      query.removeAttribute('aria-describedby');
      error.hidden = true;
      const fragment = document.createDocumentFragment();
      let lastGroup: string | undefined;
      for (const { value, element: option, theme } of matches) {
        const group = theme ? tools.label(['主题字体','Theme fonts']) : groups.get(familyKey(value));
        if (group && group !== lastGroup) {
          const header = element('div', 'menu-label word-font-section', group);
          header.setAttribute('role', 'presentation');
          fragment.append(header);
          lastGroup = group;
        }
        const faces = size || theme ? undefined : localFaces.get(familyKey(value));
        if(!faces || faces.size<2){
          fragment.append(option);
          continue;
        }
        const row=element('div','word-font-family-row');
        row.setAttribute('role','presentation');
        const variants=element('div','word-font-variants');
        variants.hidden=true;
        variants.id=option.id+'-faces';
        const toggle=button('›',()=>{
          const show=variants.hidden;
          if(show && !variants.childElementCount)fillFaces();
          for(const other of list.querySelectorAll<HTMLElement>('.word-font-variants:not([hidden])')){
            other.hidden=true;
            other.previousElementSibling?.setAttribute('aria-expanded','false');
          }
          toggle.setAttribute('aria-expanded',String(show));
          variants.hidden=!show;
          if(show)row.scrollIntoView({block:'nearest'});
        });
        toggle.className='word-font-expand';
        toggle.setAttribute('aria-label',tools.label(['展开字族','Show faces'])+' '+value);
        toggle.setAttribute('aria-expanded','false');
        toggle.setAttribute('aria-controls',variants.id);
        const fillFaces=()=>{
          for(const code of [...faces].sort()){
            const face={bold:!!(code&2),italic:!!(code&1)};
            const name=tools.label(face.bold ? face.italic ? ['粗斜体','Bold italic'] : ['粗体','Bold']
              : face.italic ? ['斜体','Italic'] : ['常规体','Regular']);
            const use=button(name,()=>choose(value,face));
            use.setAttribute('aria-label',value+' · '+name);
            use.style.fontFamily=option.style.fontFamily;
            use.style.fontWeight=face.bold?'700':'400';
            use.style.fontStyle=face.italic?'italic':'normal';
            variants.append(use);
          }
        };
        row.append(option,toggle,variants);
        fragment.append(row);
      }
      list.replaceChildren(fragment);
      const best = !size && term ? items.find(([id])=>lookup.get(id)?.includes(term))?.[0] : undefined;
      const selected = preserve ?? (search ? exact ?? suggestion ?? best ?? (!size ? items[0]?.[0] : undefined) : undefined);
      point(selected ? matches.findIndex(item => item.value === selected) : search ? -1 : selectedIndex, Boolean(preserve));
      custom.hidden = size || localOnly || !search || matches.length > 0 || !normalize(query.value);
      if (!custom.hidden) {
        custom.textContent = tools.label(['使用此字体名', 'Use this family name']);
        custom.setAttribute('aria-label', custom.textContent);
        paintPreview(query.value.trim());
        source.hidden = false;
        source.textContent = tools.label(['无匹配字体', 'No matching fonts']) + ' · ' + (source.textContent || query.value.trim());
      }
    };
    query.addEventListener('input', event => {
      positions.fill(0);
      if (!query.hasAttribute('data-composing')) filter(undefined, event instanceof InputEvent && event.inputType.startsWith('insert'));
    });
    query.addEventListener('compositionstart', () => { query.dataset.composing = '' });
    query.addEventListener('compositionend', () => { delete query.dataset.composing; filter() });
    query.addEventListener('keydown', event => {
      if (event.isComposing) return;
      if(event.key==='Escape'&&!help.hidden){
        event.preventDefault();
        event.stopPropagation();
        explain.click();
        return;
      }
      if (size && event.key === 'Tab') {
        // A typed draft becomes a format only on Enter or an option click.
        event.preventDefault();
        tools.app.popups.close();
        if (trigger.isConnected) trigger.focus({ preventScroll: true });
        return;
      }
      if (size && !query.value && (event.key === 'Home' || event.key === 'End')) {
        event.preventDefault();
        event.stopPropagation();
        if (matches.length) point(event.key === 'Home' ? 0 : matches.length - 1, true);
      } else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
        event.preventDefault();
        if (matches.length) point(Math.max(0, Math.min(matches.length - 1, active + (event.key === 'ArrowUp' ? -1 : 1))), true);
      } else if (event.key === 'Enter') {
        event.preventDefault();
        event.stopPropagation();
        if(!localOnly || matches[active]) choose(matches[active]?.value || query.value || value,undefined,matches[active]?.theme);
      }
    });
    filter();
    expanded(true);
    // Opening a picker replaces a transient selection toolbar. Pin that picker
    // to the original box, never to a different selection in the Home ribbon.
    const floating = wrap.closest('.word-selection-toolbar') ? wrap.getBoundingClientRect() : undefined;
    tools.app.popups.toolbar(() => {
      if (floating) return release?.isCurrent?.() === false ? undefined : floating;
      // An IME commit can replace the Home controls while this query has focus.
      // Re-anchor only on the same ribbon and the same captured document range.
      if (!trigger.isConnected) {
        if (!ribbon?.isConnected || !release?.isCurrent?.()) return;
        const next = [...ribbon.querySelectorAll<HTMLInputElement>('.word-font-combo input:enabled')]
          .find(node=>node.ariaLabel===label && node.getClientRects().length);
        if (!next) return;
        expanded(false);
        trigger = next;
        expanded(true);
      }
      return trigger.closest('.word-font-combo')?.getBoundingClientRect();
    }, pane, () => {
      expanded(false);
      previewOnPaper?.();
      release?.();
    }, wrap);
    query.focus({ preventScroll: true });
    if (size) matches[active]?.element.scrollIntoView({block:'nearest'});
    if (!size) void discoverWordFonts().then(fonts => {
      if (!pane.isConnected) return;
      const keep = query.value ? matches[active]?.value : undefined;
      collect(fonts);
      list.dataset.wordFontReady = '';
      if (!query.hasAttribute('data-composing')) {
        filter(keep);
        if (!query.value) matches[active]?.element.scrollIntoView({ block:'nearest' });
      }
    });
  };
  control.addEventListener('pointerdown', event => { if (event.pointerType === 'mouse') event.preventDefault() });
  control.addEventListener('click', open);
  control.addEventListener('keydown', event => {
    if(event.isComposing)return;
    if (!size && (event.key==='Home'||event.key==='End') && !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault();
      const at=event.key==='Home'?0:control.value.length;
      control.setSelectionRange(at,at);
      control.scrollLeft=at?control.scrollWidth:0;
      return;
    }
    if (!['ArrowDown', ' ', 'Enter'].includes(event.key)) return;
    event.preventDefault();
    open();
  });
  return wrap;
}
