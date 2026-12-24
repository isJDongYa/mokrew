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
import { cloneWordElement } from './word-dom.js';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';

export function wordCitationTool(tools:WordTools, at:{paragraphId:string;offset:number}, options:OfficeOption[], editable:boolean) {
  let additional: { tag: HTMLSelectElement; pages: HTMLInputElement }[] = [];
  return tools.form(['引文','Citation'], 'quote', [
    {id:'tag', label:['文献来源','Source'], options},
    {id:'pages', label:['页码或范围','Page or range']},
  ], editable && options.length ? values => ({
    ...at, kind:'word.insertCitation',
    sources:[{tag:values.tag, pages:values.pages}, ...additional.map(row=>({tag:row.tag.value,pages:row.pages.value}))],
  }) : undefined,'position', form=>{
    const first=form.querySelector('select');
    if (!first) return;
    const submit=form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!submit) return;
    const update=()=>{
      const used=new Set([first.value,...additional.map(row=>row.tag.value)]);
      for (const select of [first,...additional.map(row=>row.tag)]) {
        for (const option of select.options) option.disabled=option.value!==select.value && used.has(option.value);
      }
      add.disabled=used.size>=options.length;
    };
    const add=button(tools.label(['添加文献来源','Add source']),()=>{
      const tag=cloneWordElement(first, HTMLSelectElement, true);
      const available=Array.from(tag.options).find(o=>!o.disabled && o.value!==first.value);
      if (!available) return;
      tag.value=available.value;
      const sourceLabel=tools.label(['其他文献来源','Additional source']);
      tag.setAttribute('aria-label',sourceLabel);
      const pageLabel=tools.label(['页码或范围','Page or range']);
      const pages=input(pageLabel);
      const row={tag,pages};
      const group=element('fieldset');
      const remove=button(tools.label(['移除此来源','Remove this source']),()=>{
        additional=additional.filter(r=>r!==row);
        group.remove();
        update();
        add.focus();
      });
      group.append(field(sourceLabel,tag),field(pageLabel,pages),remove);
      form.insertBefore(group,add);
      additional.push(row);
      update();
      tag.focus();
    });
    form.insertBefore(add,submit);
    form.addEventListener('change',update);
    update();
    return ()=>{additional=[]};
  });
}
