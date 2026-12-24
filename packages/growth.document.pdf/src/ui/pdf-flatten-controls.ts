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
import type { PdfEdit } from './pdf-edit.js';
import { element } from '@mokrew/workbench/ui/elements';
import { records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';

export function pdfFlattenControl(view: OfficeView<PdfEdit>, targets: Fields[], kind: 'fields' | 'annotations', pageNumber: number,
  copyFields?: (fieldIds:string[],includeLinkBorder?:boolean)=>Promise<void>) {
  const { tools } = view;
  const fields = kind === 'fields';
  const title = tools.label(copyFields && !fields ? ['导出批注扁平化副本','Export flattened annotation copy'] : copyFields ? ['导出字段扁平化副本','Export flattened form copy']
    : fields ? ['展平字段', 'Flatten fields'] : ['展平批注', 'Flatten annotations']);
  return tools.action([title, title], 'layers', anchor => {
    const panel = element('div', 'menu form-popover');
    const form = element('form');
    const choices = element('fieldset');
    choices.append(element('legend', '', title));
    const inputs = targets.map((target, index) => {
      const caption = stringValue(fields ? target.name : target.contents ?? target.title ?? target.subtype) || String(index + 1);
      const label = element('label', 'office-flatten-option');
      label.dataset.flattenTarget=caption;
      const input = element('input');
      input.type = 'checkbox';
      input.value = stringValue(target.id);
      const pages=fields ? [...new Set(records(target.widgets).map(widget=>Number(widget.pageNumber)).filter(page=>Number.isSafeInteger(page)&&page>0))]
        .sort((left,right)=>left-right) : [];
      const range=pages.length ? ' · '+tools.label(['页 ','Pages '])+pages.join(', ') : '';
      label.append(input, element('span', '', caption+range));
      choices.append(label);
      return input;
    });
    const border=element('input');
    border.type='checkbox';
    if(!fields&&targets.some(item=>item.subtype==='Link')){
      const frame=element('label','office-flatten-option');
      frame.append(border,element('span','',tools.label(['将链接边框一起画进页面','Include link borders on the page'])));
      choices.append(frame);
    }
    const submit = element('button', 'primary-button', tools.label(copyFields ? ['导出副本','Export copy'] : ['展平', 'Flatten']));
    submit.type = 'submit';
    submit.disabled = true;
    form.append(choices, submit);
    form.addEventListener('change', () => { submit.disabled = !inputs.some(input => input.checked) });
    form.addEventListener('submit', event => {
      event.preventDefault();
      const picked = inputs.filter(input => input.checked).map(input => input.value);
      if (!picked.length || submit.disabled) return;
      submit.disabled = true;
      tools.app.act(async () => {
        try {
          if (copyFields) await copyFields(picked,border.checked);
          else await tools.dispatch(fields ? { operation: 'flattenFields', fieldIds: picked }
            : { operation: 'flattenAnnotations', pageNumber, annotationIds: picked,includeLinkBorder:border.checked });
          if (panel.isConnected) tools.app.popups.close();
        } finally { submit.disabled = false }
      });
    });
    panel.append(form);
    tools.app.popups.open(anchor, panel);
  }, { disabled: targets.length === 0 });
}
