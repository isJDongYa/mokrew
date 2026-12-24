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
import { itemAt, isList, isObject } from '@mokrew/contracts/field-values';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { numeric, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { editablePdfField, pdfFieldOptions } from './office-pdf.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type FormValue = string | string[] | null;
type TextControl = HTMLInputElement | HTMLTextAreaElement;
type SetValue = (name: string, value: FormValue, selectedIndexes?: number[]) => Promise<void>;

export function pdfFieldTypeCaption(field:Fields): Caption {
  const flags=numeric(field.flags);
  if (field.type==='Tx') return flags&(1<<12) ? ['多行文本','Multiline text'] : ['文本','Text'];
  if (field.type==='Ch') return flags&(1<<17) ? ['下拉列表','Dropdown'] : ['列表','List'];
  if (field.type==='Btn') return flags&(1<<16) ? ['按钮','Pushbutton'] : flags&(1<<15)
    ? ['单选','Radio'] : ['复选框','Checkbox'];
  return field.type==='Sig' ? ['签名','Signature'] : ['字段','Field'];
}

function isoDate(value: string, format: string): string {
  if (!value) return '';
  const us = format !== 'yyyy-mm-dd' && /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/u.exec(value);
  const iso = us ? itemAt(us, 3)+'-'+itemAt(us, 1).padStart(2,'0')+'-'+itemAt(us, 2).padStart(2,'0') : value;
  if (!/^\d{4}-\d{2}-\d{2}$/u.test(iso) || iso.startsWith('0000')) return '';
  const date=new Date(iso+'T00:00:00Z');
  return Number.isFinite(date.getTime()) && date.toISOString().slice(0,10)===iso ? iso : '';
}

function pdfDate(value: string, format: string): string {
  if (!value || !format || format==='yyyy-mm-dd') return value;
  const [year,month,day]=value.split('-');
  return format==='mm/dd/yyyy' ? `${month}/${day}/${year}` : `${Number(month)}/${Number(day)}/${year}`;
}

function limitText(control: TextControl, limit: number, overflow:()=>void): void {
  control.dataset.maxLength = String(limit);
  let last = control.value;
  function restore() {
    if ([...control.value].length <= limit || [...control.value].length < [...last].length) last = control.value;
    else { control.value = last;queueMicrotask(overflow) }
  }
  control.addEventListener('beforeinput', event => {
    if (!(event instanceof InputEvent)) return;
    const edit = event;
    if (edit.isComposing || edit.data === null || !edit.inputType.startsWith('insert')
      || control.selectionStart === null || control.selectionEnd === null) return;
    const start = control.selectionStart;
    const end = control.selectionEnd;
    const available = limit - [...control.value.slice(0, start) + control.value.slice(end)].length;
    const inserted = [...edit.data];
    if (inserted.length <= available) return;
    edit.preventDefault();
    queueMicrotask(overflow);
    if (available > 0) {
      control.setRangeText(inserted.slice(0, available).join(''), start, end, 'end');
      control.dispatchEvent(new Event('input', { bubbles: true }));
    }
  });
  control.addEventListener('input', event => { if (!(event instanceof InputEvent && event.isComposing)) restore() });
  control.addEventListener('compositionend', restore);
}

export function orderPdfFormFields(fields: Fields[], orders: Fields[]): Fields[] {
  const positions = new Map<string, number>();
  for (const order of orders) if (isList(order.entries)) {
    for (const item of order.entries) {
      if (isObject(item) && item.subtype === 'Widget' && typeof item.id === 'string') positions.set(item.id, positions.size);
    }
  }
  const position = (field: Fields) => isList(field.widgets) ? field.widgets.filter(isObject)
    .reduce((first, widget) => Math.min(first, positions.get(stringValue(widget.id)) ?? Infinity), Infinity) : Infinity;
  return [...fields].sort((left, right) => position(left) - position(right));
}

function formControl(app: Workbench, item: Fields, set: SetValue, widget?: Fields) {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  if (item.terminal === false || !['Tx', 'Btn', 'Ch'].includes(stringValue(item.type))) return;
  const name = stringValue(item.name);
  if (!name) return;
  const flags = numeric(item.flags);
  if (item.type === 'Btn' && (flags & (1 << 16))) return;
  const options = pdfFieldOptions(item);
  const checkbox = item.type === 'Btn' && !(flags & (1 << 15)) && options.filter(([value]) => value !== 'Off').length === 1;
  const checkValue = checkbox ? options.find(([value]) => value !== 'Off')?.[0] ?? '' : '';
  const editable = editablePdfField(item);
  const choice = item.type === 'Ch';
  const duplicates = choice && new Set(options.map(([id]) => id)).size < options.length;
  const radio = item.type === 'Btn' && Boolean(flags & (1 << 15));
  const radioValue = widget && radio
    ? pdfFieldOptions({ ...item, widgets: [widget] }).find(([value]) => value !== 'Off')?.[0] : undefined;
  const clearable = editable && (item.type === 'Tx' || checkbox || radio && !(flags & (1 << 14))
    || choice && (item.inheritedValue === undefined || Boolean(flags & (1 << 21))));
  const dateFormat=stringValue(item.dateFormat);
  const dateInput=Boolean(dateFormat) && (!item.value || Boolean(isoDate(stringValue(item.value),dateFormat)));
  const control = radioValue ? input('', '', 'radio') : checkbox ? input('', '', 'checkbox') : item.type === 'Btn' || choice && !(flags & (1 << 18))
    ? element('select') : item.type === 'Tx' && (flags & (1 << 12)) ? element('textarea')
      : input(name, '', dateInput ? 'date' : item.type === 'Tx' && (flags & (1 << 13)) ? 'password' : 'text');
  let value: FormValue = isList(item.value) ? item.value.map(stringValue) : item.value === undefined ? null : stringValue(item.value);
  let confirmed = value;
  let revision = 0;
  let pending: Promise<void> | undefined;
  let composition: PromiseWithResolvers<void> | undefined;
  let blank: HTMLOptionElement | undefined;
  if (control instanceof HTMLSelectElement) {
    control.multiple = choice && Boolean(flags & (1 << 21));
    if (choice && !control.multiple && (clearable || value === null)) {
      blank = new Option(local('未选择', 'No selection'), '');
      blank.disabled = !clearable;
      control.append(blank);
    }
    control.append(...options.map(([id, caption]) => new Option(officeLabel(app, caption), id)));
  }
  const issue = element('span','office-form-error');
  issue.id='pdf-form-issue-'+crypto.randomUUID();
  issue.setAttribute('role', 'status');
  control.disabled = !editable;
  control.setAttribute('aria-label', name);
  control.setAttribute('aria-describedby',issue.id);
  if (flags & 2) control.setAttribute('aria-required', 'true');
  if (dateFormat) control.dataset.pdfDateFormat=dateFormat;
  function selectedIndexes(): number[] | undefined {
    if (!duplicates || !(control instanceof HTMLSelectElement) || selected() === null) return;
    return [...control.selectedOptions].map(option => option.index - (blank ? 1 : 0));
  }
  const selectionKey = () => JSON.stringify([selected(), selectedIndexes()]);
  function showValue(next: FormValue, indexes?: number[]) {
    if ((checkbox || radioValue) && control instanceof HTMLInputElement) control.checked = next === (radioValue ?? checkValue);
    else if (control instanceof HTMLSelectElement) {
      const values = new Set(isList(next) ? next : next === null ? [] : [next]);
      control.selectedIndex = -1;
      const chosen = indexes && new Set(indexes);
      for (const option of control.options) {
        option.selected = option === blank ? next === null :
          chosen ? chosen.has(option.index - (blank ? 1 : 0)) : values.delete(option.value);
      }
    } else control.value = typeof next === 'string' ? dateInput ? isoDate(next,dateFormat) : next : '';
    report(next);
  }
  function issueFor(next: FormValue): string {
    if (control.validity.badInput || dateFormat && typeof next === 'string' && next && !isoDate(next,dateFormat)) {
      return local('请输入有效日期 · ', 'Enter a valid date · ') + dateFormat;
    }
    if(typeof next==='string' && item.type==='Tx' && typeof item.maxLength==='number' && [...next].length>item.maxLength) {
      return local('第 '+(item.maxLength+1)+' 个字符起超出上限 ','Character '+(item.maxLength+1)+' exceeds the limit of ')+item.maxLength;
    }
    if (flags & 2 && (next === null || next.length === 0 || item.type === 'Btn' && next === 'Off')) {
      return local('此字段必填', 'This field is required');
    }
    return '';
  }
  function report(next: FormValue, message=issueFor(next)): void {
    control.setAttribute('aria-invalid',String(Boolean(message)));
    issue.textContent=message;
    issue.hidden=!message;
  }
  function keepDraftFocus(): void {
    if (!widget) return;
    control.focus({preventScroll:true});
    requestAnimationFrame(()=>{
      if (control.isConnected && control.getClientRects().length && control.getAttribute('aria-invalid')==='true') {
        control.focus({preventScroll:true});
      }
    });
  }
  function validateDraft(): boolean {
    if (!editable) return true;
    const next=selected();
    const message=issueFor(next);
    if (!message || !control.validity.badInput && JSON.stringify(next)===JSON.stringify(confirmed)) return true;
    report(next,message);
    keepDraftFocus();
    return false;
  }
  function selected(): FormValue {
    if (radioValue && control instanceof HTMLInputElement) return control.checked ? radioValue : 'Off';
    if (checkbox && control instanceof HTMLInputElement) return control.checked ? checkValue : 'Off';
    if (control instanceof HTMLSelectElement) {
      if (control.multiple) return [...control.selectedOptions].map(option => option.value);
      if (control.selectedOptions[0] === blank || control.selectedIndex < 0) return null;
    }
    return dateInput ? pdfDate(control.value,dateFormat) : control.value;
  }
  function change(next: FormValue, indexes = selectedIndexes()): Promise<void> {
    if (!editable || JSON.stringify([value, valueIndexes]) === JSON.stringify([next, indexes])) return pending ?? Promise.resolve();
    const generation = ++revision;
    value = next;
    valueIndexes = indexes;
    showValue(next, indexes);
    const sent = selectionKey();
    const update = (async () => {
      try {
        await set(name, next, indexes);
        confirmed = next;
        confirmedIndexes = indexes;
        if (generation === revision) displayed = sent;
      }
      catch (error) {
        if (generation === revision) {
          value = confirmed;
          valueIndexes = confirmedIndexes;
          if (widget) {
            report(next,error instanceof Error ? error.message : String(error));
            keepDraftFocus();
          } else showValue(confirmed, confirmedIndexes);
        }
        throw error;
      }
    })().finally(() => { if (generation === revision) pending = undefined });
    pending = update;
    return update;
  }
  async function commit(): Promise<void> {
    await composition?.promise;
    if (widget && !control.isConnected) return;
    if (!validateDraft()) throw new Error(issue.textContent ?? 'Invalid PDF form value');
    await change(selected());
  }
  showValue(value, duplicates && isList(item.selectedIndexes) ? item.selectedIndexes.map(Number) : undefined);
  let valueIndexes = selectedIndexes();
  let confirmedIndexes = valueIndexes;
  // The DOM can represent an unset value as an empty string and unselected
  // radio buttons as Off. Compare against the value actually shown at mount.
  let displayed = selectionKey();
  const hasDraft = () => Boolean(composition || pending || control.validity.badInput ||
    selectionKey() !== displayed);
  if (widget && editable && choice && (flags&(1<<17)) && control instanceof HTMLSelectElement && !control.multiple) {
    const dropdown=control;
    const open=(step=0)=>{
      const entries=[...dropdown.options].filter(option=>!option.disabled);
      if (!entries.length || dropdown.getAttribute('aria-expanded')==='true') return;
      const selectedIndex=entries.findIndex(option=>option.selected);
      const initialFocus=Math.min(entries.length-1,Math.max(0,selectedIndex+step));
      dropdown.focus({preventScroll:true});
      dropdown.setAttribute('aria-expanded','true');
      app.popups.menu(dropdown,entries.map(option=>({label:option.label,checked:option.selected,run:()=>{
        dropdown.focus({preventScroll:true});
        const next=option===blank ? null : option.value;
        const issue=issueFor(next);
        if (issue) {report(next,issue);return}
        dropdown.selectedIndex = option.index;
        app.act(()=>change(next));
      }})),{initialFocus,onClose:()=>dropdown.setAttribute('aria-expanded','false')});
    };
    dropdown.setAttribute('aria-haspopup','menu');
    dropdown.setAttribute('aria-expanded','false');
    dropdown.addEventListener('pointerdown',event=>{
      if (event.button!==0) return;
      event.preventDefault();open();
    });
    dropdown.addEventListener('keydown',event=>{
      if (!['ArrowDown','ArrowUp','Enter',' '].includes(event.key) || event.isComposing) return;
      event.preventDefault();event.stopPropagation();
      open(event.key==='ArrowDown' ? 1 : event.key==='ArrowUp' ? -1 : 0);
    });
  }
  if (item.type === 'Tx' && !dateInput && typeof item.maxLength === 'number' && !(control instanceof HTMLSelectElement)) limitText(control,item.maxLength,()=>{
    issue.hidden=false;
    issue.setAttribute('role','status');
    issue.textContent=local('最多 '+item.maxLength+' 个字符，从第 '+(Number(item.maxLength)+1)+' 个起未输入。',
      'Limit '+item.maxLength+'. Characters from '+(Number(item.maxLength)+1)+' were not entered.');
  });
  control.addEventListener('compositionstart', () => {
    if (widget) composition = Promise.withResolvers<void>();
  });
  control.addEventListener('compositionend', () => {
    composition?.resolve();
    composition = undefined;
  });
  control.addEventListener('change', () => { if (validateDraft()) app.act(commit) });
  control.addEventListener('input', () => report(selected()));
  control.addEventListener('keydown',event=>{
    if (!(event instanceof KeyboardEvent) || event.isComposing || event.key!=='Escape' || pending
      || selectionKey()===JSON.stringify([confirmed, confirmedIndexes]) && !control.validity.badInput) return;
    event.preventDefault();
    event.stopPropagation();
    showValue(confirmed, confirmedIndexes);
  });
  const clear = clearable && !widget ? button(local('清空 ' + name, 'Clear ' + name), () => {
    const next = item.type === 'Btn' ? 'Off' : choice ? flags & (1 << 21) ? [] : null : '';
    showValue(next);
    if (validateDraft()) app.act(() => change(next));
    else control.focus({preventScroll:true});
  }, 'eraser') : undefined;
  return { name, control, issue, clear, commit, validateDraft, hasDraft };
}

export function mountPdfFormFields(app: Workbench, target: HTMLElement, fields: Fields[], set: SetValue): void {
  for (const item of fields) {
    const entry = formControl(app, item, set);
    if (!entry) continue;
    const { name, control, issue, clear } = entry;
    const row = element('div', 'office-form-row');
    const caption = field(stringValue(item.alternateName) || name, control);
    if (caption.firstElementChild) {
      caption.firstElementChild.id = 'pdf-form-label-' + crypto.randomUUID();
      control.setAttribute('aria-labelledby', caption.firstElementChild.id);
    }
    row.append(caption);
    if (clear) row.append(clear);
    row.append(issue);
    target.append(row);
  }
}

export function pdfPageFormWidget(app: Workbench, field: Fields, widget: Fields, set: SetValue) {
  const entry = formControl(app, field, set, widget);
  if (!entry) return;
  const { name, control, issue } = entry;
  const frame = element('div', 'pdf-page-widget');
  frame.dataset.pdfWidget = stringValue(widget.id);
  const label=stringValue(field.alternateName) || name;
  const widgets=isList(field.widgets) ? field.widgets : [];
  const shared=widgets.length>1 ? officeLabel(app, ['共用 '+widgets.length+' 处控件', 'Shared by '+widgets.length+' widgets']) : '';
  frame.title = shared ? label+' · '+shared : label;
  frame.toggleAttribute('data-readonly', control.disabled);
  control.setAttribute('aria-label', label);
  if (shared) control.setAttribute('aria-description',shared);
  if (control instanceof HTMLInputElement && control.type === 'radio') control.name = 'pdf-widget-' + name;
  frame.append(control, issue);
  return { frame, control, commit: entry.commit, validateDraft: entry.validateDraft, hasDraft: entry.hasDraft };
}
