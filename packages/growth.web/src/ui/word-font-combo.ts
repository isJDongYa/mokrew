import { button, element, icon, input } from './dom.js';
import type { Caption, OfficeOption, OfficeTools } from './office-ribbon.js';

export function wordFontCombo(tools: OfficeTools, caption: Caption, kind: 'family' | 'size', value: string,
  options: readonly OfficeOption[], change?: (value: string) => void, holdTarget?: () => (() => void) | undefined,
  previewOnPaper?: (value?: string) => void): HTMLElement {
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
  const normalize = (text: string): string | undefined => {
    const candidate = text.trim();
    if (size) {
      if (!/^\d+(?:[.,]\d+)?\s*(?:pt)?$/iu.test(candidate)) return;
      const number = Number(candidate.replace(/\s*pt$/iu, '').replace(',', '.'));
      return number >= 1 && number <= 400 && Number.isInteger(number * 2) ? String(number) : undefined;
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
      ? ['输入 1–400 磅，精确到半磅。', 'Enter 1–400 points in half-point increments.']
      : ['请输入有效的字体名称。', 'Enter a valid font name.']));
    error.hidden = true;
    error.id = list.id + '-error';
    error.setAttribute('role', 'status');
    pane.append(query, list, preview, error);
    if (value && !options.some(option => option[0] === value) && normalize(value) === value && value !== tools.label(['混合', 'Mixed'])) {
      options = [[value, [value, value]], ...options];
    }
    let matches: { value: string; element: HTMLButtonElement }[] = [];
    let active = -1;
    const paintPreview = (candidate?: string) => {
      const sample = normalize(candidate ?? '');
      if (size) preview.style.fontSize = sample ? Math.min(25, Number(sample)) + 'pt' : '';
      else preview.style.fontFamily = sample ?? '';
      preview.textContent = selection || sample || value || label;
    };
    const choose = (candidate: string) => {
      const next = normalize(candidate);
      if (next === undefined) {
        query.setAttribute('aria-invalid', 'true');
        query.setAttribute('aria-describedby', error.id);
        error.hidden = false;
        return;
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
    };
    const filter = () => {
      const search = query.value.trim().toLocaleLowerCase();
      const items = options.filter(([item, name]) => item.toLocaleLowerCase().includes(search)
        || tools.label(name).toLocaleLowerCase().includes(search));
      matches = items.map(([value, caption], index) => {
        const option = button(tools.label(caption), () => choose(value), undefined, 'word-font-combo-option');
        option.id = list.id + '-' + index;
        option.tabIndex = -1;
        option.setAttribute('role', 'option');
        option.setAttribute('aria-selected', String(control.value === value));
        option.addEventListener('pointerdown', event => event.preventDefault());
        option.addEventListener('pointerenter', () => { paintPreview(value); previewOnPaper?.(value) });
        option.addEventListener('pointerleave', () => { paintPreview(matches[active]?.value || control.value); previewOnPaper?.() });
        return { value, element: option };
      });
      query.removeAttribute('aria-invalid');
      query.removeAttribute('aria-describedby');
      error.hidden = true;
      list.replaceChildren(...matches.map(item => item.element));
      point(search ? -1 : matches.findIndex(item => item.value === control.value), false);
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
