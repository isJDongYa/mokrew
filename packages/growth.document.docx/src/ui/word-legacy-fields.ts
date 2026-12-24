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
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, isList, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

const kinds: Record<string, Caption> = {
  text: ['文本', 'Text'],
  checkbox: ['复选框', 'Check box'],
  dropdown: ['下拉列表', 'Drop-down list'],
};

export function wordLegacyFormTool(tools: OfficeTools, bodyFields: Fields[], editable: boolean) {
  const fields = bodyFields.filter(f => f.legacyForm);
  if (!fields.length) return;
  const available = fields.filter(f => {
    const form = object(f.legacyForm);
    return !f.locked && !f.hiddenByParent && !f.preserveReason && form.enabled !== false
      && !(isList(f.nestedFieldIds) && f.nestedFieldIds.length)
      && (form.type !== 'text' || ['regular','number','date'].includes(stringValue(form.inputType ?? 'regular')));
  });
  const options = available.map(f => {
    const form = object(f.legacyForm);
    const kind = kinds[stringValue(form.type)];
    const label = (locale: 0 | 1) => [fields.indexOf(f)+1, stringValue(form.name), kind?.[locale] ?? stringValue(form.type)].filter(Boolean).join(' · ');
    return [stringValue(f.id), [label(0),label(1)]] as const;
  });
  const selected = (id?: string) => available.find(f=>f.id===id);
  return tools.form(['填写表单域', 'Fill form field'], 'text-cursor-input', [
    {id:'id',label:['表单域','Form field'],options},
    {id:'choice',label:['选项','Choice'],options:[]},
    {id:'text',label:['填写内容','Field value']},
  ], editable && available.length ? values => ({
    kind:'word.fillLegacyFormField', fieldId:values.id,
    value:object(selected(values.id)?.legacyForm).type==='text' ? values.text : values.choice,
  }) : undefined, 'position', form => {
    const [pick,choice] = form.querySelectorAll('select');
    const text = form.querySelector('input');
    const textRow=text?.closest('label'),choiceRow=choice?.closest('label');
    if (!text || !pick || !choice || !textRow || !choiceRow) return;
    const submit = form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!submit) return;
    const hint = element('span');
    hint.setAttribute('role','status');
    submit.before(hint);
    const sync = () => {
      const current = selected(pick.value);
      if (!current) {submit.disabled=true;return}
      const data = object(current.legacyForm);
      const isText = data.type==='text';
      textRow.hidden = !isText;
      choiceRow.hidden = isText;
      text.disabled = !isText;
      choice.disabled = isText;
      choice.replaceChildren();
      const value = stringValue(current.result);
      const check = data.type==='checkbox';
      const labels = check ? ['☐','☒'] : isList(data.options) ? data.options.map(stringValue) : [];
      const counts = new Map<string,number>();
      for (const label of labels) counts.set(label,(counts.get(label) ?? 0)+1);
      for (const label of labels) {
        const option = new Option(label,label);
        option.disabled = (counts.get(label) ?? 0) > 1;
        choice.add(option);
      }
      const fallback = check ? (data.checked ?? data.defaultValue ? '☒' : '☐')
        : labels[Number(data.selectedIndex)] ?? labels[Number(data.defaultIndex)] ?? labels[0];
      choice.value = value || fallback || '';
      text.value = isText ? value || stringValue(data.defaultValue) : '';
      const validate = () => {
        const stale = !isText && (!choice.selectedOptions.length || itemAt(choice.selectedOptions, 0).disabled);
        const notes: string[] = [];
        if (stale) notes.push(tools.label(['请重新选择有效项','Select an available entry']));
        if (isText && data.inputType==='number') notes.push(tools.label(['数字','Number']));
        if (isText && data.inputType==='date') notes.push('YYYY-MM-DD');
        const length = Number(data.maxLength);
        const used = [...text.value].length;
        if (isText && length>0) notes.push(used+' / '+length);
        hint.textContent = notes.join(' · ');
        hint.hidden = !notes.length;
        submit.disabled = stale || (isText && length>0 && used>length);
      };
      choice.onchange = text.oninput = validate;
      validate();
    };
    pick.onchange = sync;
    sync();
    return undefined;
  });
}
