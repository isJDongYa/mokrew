import { button, element, field, input } from './dom.js';
import { numeric, officeLabel, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { editablePdfField, pdfFieldOptions } from './office-pdf.js';
import type { Workbench } from './web.js';

type FormValue = string | string[] | null;
type TextControl = HTMLInputElement | HTMLTextAreaElement;

function limitText(control: TextControl, limit: number): void {
  control.dataset.maxLength = String(limit);
  let last = control.value;
  function restore() {
    if ([...control.value].length <= limit || [...control.value].length < [...last].length) last = control.value;
    else control.value = last;
  }
  control.addEventListener('beforeinput', event => {
    const edit = event as InputEvent;
    if (edit.isComposing || edit.data === null || !edit.inputType.startsWith('insert')
      || control.selectionStart === null || control.selectionEnd === null) return;
    const start = control.selectionStart;
    const end = control.selectionEnd;
    const available = limit - [...control.value.slice(0, start) + control.value.slice(end)].length;
    const inserted = [...edit.data];
    if (inserted.length <= available) return;
    edit.preventDefault();
    if (available > 0) {
      control.setRangeText(inserted.slice(0, available).join(''), start, end, 'end');
      control.dispatchEvent(new Event('input', { bubbles: true }));
    }
  });
  control.addEventListener('input', event => { if (!(event as InputEvent).isComposing) restore() });
  control.addEventListener('compositionend', restore);
}

export function orderPdfFormFields(fields: Fields[], orders: Fields[]): Fields[] {
  const positions = new Map<string, number>();
  for (const order of orders) if (Array.isArray(order.entries)) {
    for (const item of order.entries) {
      if (item?.subtype === 'Widget' && typeof item.id === 'string') positions.set(item.id, positions.size);
    }
  }
  const position = (field: Fields) => Array.isArray(field.widgets) ? (field.widgets as Fields[])
    .reduce((first, widget) => Math.min(first, positions.get(stringValue(widget.id)) ?? Infinity), Infinity) : Infinity;
  return [...fields].sort((left, right) => position(left) - position(right));
}

export function mountPdfFormFields(app: Workbench, target: HTMLElement, fields: Fields[], set: (name: string, value: FormValue) => Promise<void>): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  for (const item of fields) {
    if (item.terminal === false || !['Tx', 'Btn', 'Ch'].includes(stringValue(item.type))) continue;
    const name = stringValue(item.name);
    if (!name) continue;
    const flags = numeric(item.flags);
    if (item.type === 'Btn' && (flags & (1 << 16))) continue;
    const options = pdfFieldOptions(item);
    const checkbox = item.type === 'Btn' && !(flags & (1 << 15)) && options.filter(([value]) => value !== 'Off').length === 1;
    const checkValue = checkbox ? options.find(([value]) => value !== 'Off')![0] : '';
    const editable = editablePdfField(item);
    const choice = item.type === 'Ch';
    const radio = item.type === 'Btn' && Boolean(flags & (1 << 15));
    const clearable = editable && (item.type === 'Tx' || checkbox || radio && !(flags & (1 << 14))
      || choice && (item.inheritedValue === undefined || Boolean(flags & (1 << 21))));
    const control = checkbox ? input('', '', 'checkbox') : item.type === 'Btn' || choice && !(flags & (1 << 18))
      ? element('select') : item.type === 'Tx' && (flags & (1 << 12)) ? element('textarea')
        : input(name, '', item.type === 'Tx' && (flags & (1 << 13)) ? 'password' : 'text');
    let value: FormValue = Array.isArray(item.value) ? item.value.map(stringValue) : item.value === undefined ? null : stringValue(item.value);
    let confirmed = value;
    let revision = 0;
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
    const row = element('div', 'office-form-row');
    const issue = element('span', 'office-form-error', local('此字段必填', 'This field is required'));
    issue.setAttribute('role', 'status');
    control.disabled = !editable;
    control.setAttribute('aria-label', name);
    if (flags & 2) control.setAttribute('aria-required', 'true');
    function showValue(next: FormValue) {
      if (checkbox) (control as HTMLInputElement).checked = next === checkValue;
      else if (control instanceof HTMLSelectElement) {
        const values = new Set(Array.isArray(next) ? next : next === null ? [] : [next]);
        control.selectedIndex = -1;
        for (const option of control.options) option.selected = option === blank ? next === null : values.has(option.value);
      } else control.value = typeof next === 'string' ? next : '';
      report(next);
    }
    function report(next: FormValue) {
      const invalid = Boolean(flags & 2) && (next === null || next.length === 0 || item.type === 'Btn' && next === 'Off');
      control.setAttribute('aria-invalid', String(invalid));
      issue.hidden = !invalid;
    }
    function selected(): FormValue {
      if (checkbox) return (control as HTMLInputElement).checked ? checkValue : 'Off';
      if (control instanceof HTMLSelectElement) {
        if (control.multiple) return [...control.selectedOptions].map(option => option.value);
        if (control.selectedOptions[0] === blank || control.selectedIndex < 0) return null;
      }
      return control.value;
    }
    function change(next: FormValue) {
      if (!editable || JSON.stringify(value) === JSON.stringify(next)) return;
      const generation = ++revision;
      value = next;
      showValue(next);
      app.act(async () => {
        try { await set(name, next); confirmed = next }
        catch (error) {
          if (generation === revision) { value = confirmed; showValue(confirmed) }
          throw error;
        }
      });
    }
    showValue(value);
    if (item.type === 'Tx' && typeof item.maxLength === 'number' && !(control instanceof HTMLSelectElement)) limitText(control, item.maxLength);
    control.addEventListener('change', () => change(selected()));
    control.addEventListener('input', () => report(selected()));
    const caption = field(stringValue(item.alternateName) || name, control);
    if (caption.firstElementChild) {
      caption.firstElementChild.id = 'pdf-form-label-' + crypto.randomUUID();
      control.setAttribute('aria-labelledby', caption.firstElementChild.id);
    }
    row.append(caption);
    if (clearable) row.append(button(local('清空 ' + name, 'Clear ' + name), () => change(
      item.type === 'Btn' ? 'Off' : choice ? flags & (1 << 21) ? [] : null : ''), 'eraser'));
    row.append(issue);
    target.append(row);
  }
}
