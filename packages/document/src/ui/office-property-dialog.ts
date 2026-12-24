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
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { itemAt, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function openOfficeInspection(app: Workbench, caption: Caption, name: string, signal: AbortSignal) {
  if (signal.aborted || document.querySelector('.office-inspection-dialog[open]')) return;
  const local = (label: Caption) => officeLabel(app, label);
  const dialog = element('dialog', 'pdf-scan-preview office-inspection-dialog');
  dialog.setAttribute('aria-label', local(caption));
  const header = element('header');
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', local(caption)), element('small', 'muted', name));
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'pdf-signing-body');
  const controller = new AbortController();
  const active = AbortSignal.any([signal, controller.signal]);
  const remove = () => { controller.abort(); dialog.remove() };
  signal.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove() }, { once: true });
  dialog.append(header, body);
  document.body.append(dialog);
  dialog.showModal();
  return { dialog, body, local, active };
}

const customTypes: ReadonlyArray<readonly [string, Caption]> = [
  ['lpwstr', ['文本', 'Text']], ['i4', ['整数', 'Integer']], ['r8', ['数字', 'Number']],
  ['bool', ['是或否', 'Yes or no']], ['filetime', ['日期和时间', 'Date and time']],
];

export function openOfficeCustomProperties<Command extends object>(app: Workbench, name: string, values: Fields[], signal: AbortSignal, apply: (command: Command) => Promise<void>,
  toCommand: (draft: Fields, existing?: Fields) => Command | undefined): void {
  const panel = openOfficeInspection(app, ['自定义属性', 'Custom properties'], name, signal);
  if (!panel) return;
  const { dialog, body, local } = panel;
  const form = element('form', 'pdf-signing-form');
  const existingLabel = local(['现有属性', 'Existing properties']);
  const existing = element('select');
  existing.setAttribute('aria-label', existingLabel);
  existing.append(element('option', '', local(['新建属性', 'New property'])));
  for (const item of values) {
    const name = stringValue(item.name);
    const option = element('option', '', name);
    option.value = name;
    existing.append(option);
  }
  itemAt(existing.options, 0).value = '';
  const nameLabel = local(['属性名称', 'Property name']);
  const typeLabel = local(['属性类型', 'Property type']);
  const nameField = input(nameLabel);
  nameField.maxLength = 255;
  const typeField = element('select');
  typeField.setAttribute('aria-label', typeLabel);
  const valueLabel = local(['属性值', 'Property value']);
  const value = input(valueLabel);
  const status = element('p', 'muted');
  status.setAttribute('role', 'status');
  const actions = element('div', 'pdf-signing-actions');
  const submit = textButton(local(['应用属性', 'Apply property']), () => form.requestSubmit(), 'check', 'primary-button');
  const remove = textButton(local(['删除属性', 'Remove property']), () => finish({ name: existing.value, remove: true }), 'trash-2');
  actions.append(remove, submit);

  function selectProperty(): void {
    const selected = values.find(property => property.name === existing.value);
    const type = stringValue(selected?.valueType);
    typeField.replaceChildren();
    for (const [id, label] of customTypes) {
      const option = element('option', '', local(label));
      option.value = id;
      typeField.append(option);
    }
    if (type && !customTypes.some(([existing]) => existing === type)) {
      const inherited = element('option', '', type);
      inherited.value = type;
      if (type !== 'lpstr' && type !== 'bstr') inherited.disabled = true;
      typeField.prepend(inherited);
    }
    typeField.value = type || 'lpwstr';
    nameField.value = stringValue(selected?.name);
    nameField.readOnly = Boolean(selected);
    value.value = stringValue(selected?.value);
    remove.disabled = !selected;
    status.textContent = '';
  }
  function finish(command: Fields): void {
    const selected = values.find(property => property.name === existing.value);
    const native = toCommand(command, selected);
    if (!native) {
      status.textContent = local(['同名属性已存在，请在现有属性中选择。', 'Select the existing property to change it.']);
      return;
    }
    dialog.close();
    app.act(() => apply(native));
  }
  existing.addEventListener('change', selectProperty);
  form.addEventListener('submit', event => {
    event.preventDefault();
    const type = typeField.value;
    const raw = value.value;
    const normalized = raw.trim().toLowerCase();
    const parsed = type === 'bool' ? normalized === 'true' || normalized === '1' ? true
      : normalized === 'false' || normalized === '0' ? false : undefined
      : type === 'i4' || type === 'r8' ? normalized ? Number(normalized) : undefined : raw;
    if (!nameField.value.trim() || parsed === undefined || typeof parsed === 'number' && !Number.isFinite(parsed)
      || typeField.selectedOptions[0]?.disabled) {
      status.textContent = local(['请填写属性名称和对应类型的值。', 'Enter a property name and a value of the selected type.']);
      return;
    }
    finish({ name: nameField.value, valueType: type, value: parsed });
  });
  form.append(field(existingLabel, existing), field(nameLabel, nameField), field(typeLabel, typeField),
    field(valueLabel, value), status, actions);
  body.append(form);
  selectProperty();
}
