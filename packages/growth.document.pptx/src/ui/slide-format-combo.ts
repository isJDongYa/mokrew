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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Popups } from '@mokrew/growth.web/ui/web';

let nextList = 0;

type Options = {
  popups: Popups;
  label: string;
  value: string;
  placeholder?: string;
  items: readonly string[];
  fontHint?: (value:string) => string;
  invalid: string;
  parse(value: string): string | undefined;
  apply?: (value: string) => void;
  preview?: (value?: string) => void;
  focus(field: HTMLInputElement): void;
  cancel(): void;
  settled(): void;
};

export function slideFormatCombo(options: Options): HTMLElement {
  const { label, value, items, apply, preview } = options;
  const control = element('div', 'slide-format-combo');
  const field = input(label, value);
  field.dataset.officeCommand = label;
  field.dataset.slideFormatInput = '';
  field.placeholder = options.placeholder ?? '';
  field.disabled = !apply;
  field.autocomplete = 'off';
  field.spellcheck = false;
  field.setAttribute('role', 'combobox');
  field.setAttribute('aria-autocomplete', 'list');
  field.setAttribute('aria-expanded', 'false');
  const listId = 'slide-format-options-' + ++nextList;
  field.setAttribute('aria-controls', listId);
  const list = element('div', 'menu slide-format-options');
  list.id = listId;
  list.setAttribute('role', 'listbox');
  list.setAttribute('aria-label', label);
  const values = options.fontHint ? [...new Set(value ? [value,...items] : items)]
    : value && !items.includes(value) ? [value,...items] : items;
  const aliases:Record<string,string> = {
    '苹方-简':'pfj pingfangjian pingfangsc', '微软雅黑':'wryh weiruanyahei microsoftyahei',
    '宋体':'st songti simsun', '黑体':'ht heiti simhei',
  };
  let choices: HTMLElement[] = [];
  let active = -1;
  let dismiss: (() => void) | undefined;
  let composing = false;
  let filtering = false;
  let current = value;

  function resetValue(): void {
    field.value = current;
    field.setCustomValidity('');
    field.removeAttribute('aria-invalid');
    filtering = false;
  }

  function submit(raw: string): void {
    const picked = options.parse(raw);
    if (picked === undefined) {
      field.setAttribute('aria-invalid', 'true');
      field.setCustomValidity(options.invalid);
      field.reportValidity();
      return;
    }
    dismiss?.();
    current = picked;
    resetValue();
    apply?.(picked);
  }

  function paint(): void {
    const query = filtering ? field.value.trim().toLocaleLowerCase() : '';
    choices = values.filter(item => item.toLocaleLowerCase().includes(query)
      || (options.fontHint && aliases[item]?.includes(query))).map((item, index) => {
      const choice = element('div', 'slide-format-option');
      const caption = element('span', 'slide-format-name', item);
      choice.append(caption);
      if (options.fontHint) {
        caption.style.fontFamily=JSON.stringify(item);
        const hint=options.fontHint(item);
        if (hint) choice.append(element('small','slide-format-hint',hint));
        choice.title=hint ? item+' · '+hint : item;
        choice.setAttribute('aria-label',item);
      }
      choice.id = listId + '-' + index;
      choice.dataset.value = item;
      choice.setAttribute('role', 'option');
      choice.setAttribute('aria-selected', String(item === current));
      choice.addEventListener('pointerdown', event => event.preventDefault());
      choice.addEventListener('pointerenter', () => preview?.(item));
      choice.addEventListener('pointerleave', () => preview?.());
      choice.addEventListener('click', () => submit(item));
      return choice;
    });
    active = -1;
    field.removeAttribute('aria-activedescendant');
    list.replaceChildren(...choices);
  }

  function open(): void {
    if (dismiss || !choices.length) return;
    field.setAttribute('aria-expanded', 'true');
    dismiss = options.popups.listbox(control, list, () => {
      dismiss = undefined;
      field.setAttribute('aria-expanded', 'false');
      field.removeAttribute('aria-activedescendant');
      preview?.();
    });
  }

  function filter(): void {
    filtering = true;
    field.setCustomValidity('');
    field.removeAttribute('aria-invalid');
    preview?.();
    paint();
    if (choices.length) open();
    else dismiss?.();
  }

  const toggle = button(label, () => {
    field.focus({ preventScroll: true });
    if (dismiss) { dismiss(); return }
    filtering = false;
    paint();
    open();
  }, 'chevron-down', 'slide-format-toggle');
  toggle.setAttribute('aria-hidden', 'true');
  toggle.tabIndex = -1;
  toggle.disabled = !apply;
  toggle.addEventListener('pointerdown', event => event.preventDefault());
  field.addEventListener('compositionstart', () => { composing = true; dismiss?.() });
  field.addEventListener('compositionend', () => { composing = false; filter() });
  field.addEventListener('input', event => { if (!composing && !('isComposing' in event && event.isComposing)) filter() });
  field.addEventListener('focus', () => options.focus(field));
  field.addEventListener('blur', () => {
    dismiss?.();
    resetValue();
    options.settled();
  });
  field.addEventListener('keydown', event => {
    if (composing || event.isComposing || event.keyCode === 229) { event.stopPropagation(); return }
    if (!['ArrowDown', 'ArrowUp', 'Enter', 'Escape'].includes(event.key)) return;
    if (event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
    event.preventDefault();
    event.stopPropagation();
    if (event.key === 'Escape') {
      dismiss?.();
      resetValue();
      options.cancel();
      return;
    }
    if (event.key === 'Enter') {
      submit((dismiss && choices[active]?.dataset.value) || field.value);
      return;
    }
    if (!dismiss) { paint(); open() }
    if (!choices.length) return;
    const last = choices.length - 1;
    if (active >= 0) choices[active]?.removeAttribute('data-active');
    const currentIndex = active >= 0 ? active : choices.findIndex(choice => choice.dataset.value === current);
    active = currentIndex === -1 && event.key === 'ArrowUp' ? last
      : Math.max(0, Math.min(last, currentIndex + (event.key === 'ArrowDown' ? 1 : -1)));
    const choice = itemAt(choices, active);
    choice.dataset.active = '';
    field.setAttribute('aria-activedescendant', choice.id);
    choice.scrollIntoView({ block: 'nearest' });
    preview?.(choice.dataset.value);
  });
  control.append(field, toggle);
  return control;
}
