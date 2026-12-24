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
import type { Caption } from '@mokrew/workbench/ui/values';

export function sheetFindConditions(label:(caption:Caption)=>string,cell:string|undefined,
  apply:(mode:string,types:string[])=>void,close:()=>void) {
  const pane=element('section','sheet-find-options sheet-find-special');
  const choices=element('div','sheet-find-conditions');
  const data=element('div','sheet-find-data');
  const kinds=element('div','sheet-find-data');
  kinds.append(element('span','',label(['数据类型','Data types'])));
  const option=(parent:HTMLElement,name:string,caption:Caption,radio=false)=>{
    const row=element('label');
    const field=input(label(caption),name,radio?'radio':'checkbox');
    if(radio)field.name='locate-condition';
    else field.checked=true;
    row.append(field,label(caption));
    parent.append(row);
    return field;
  };
  const conditions=[
    ['data',['数据','Data']],['comments',['批注和备注','Notes and comments']],['blanks',['空值','Blanks']],
    ['visible',['可见单元格','Visible cells only']],['last',['最后一个单元格','Last used cell']],['region',['当前数据区域','Current region']],
    ['objects',['对象','Objects']],['different-row',['行内容差异单元格','Row differences']],
    ['different-column',['列内容差异单元格','Column differences']],['merges',['合并单元格','Merged cells']],
  ] as const;
  const radios=conditions.map(([id,caption],index)=>option(index?choices:pane,id,caption,true));
  itemAt(radios, 0).checked=true;
  const formulas=[option(data,'constants',['常量','Constants']),option(data,'formulas',['公式','Formulas'])];
  const types=[option(kinds,'number',['数字','Numbers']),option(kinds,'text',['文本','Text']),
    option(kinds,'boolean',['逻辑值','Logical']),option(kinds,'error',['错误','Errors'])];
  const basis=element('small','muted');
  const actions=element('div','sheet-find-actions');
  const selected=()=>radios.find(r=>r.checked)?.value??'';
  const checked=(list:HTMLInputElement[])=>list.filter(box=>box.checked).map(box=>box.value);
  const locate=button(label(['定位','Go to']),()=>{
    const mode=selected(),values=checked(types),kinds=checked(formulas);
    close();
    apply(mode==='data'&&kinds.length===1?itemAt(kinds, 0):mode,mode==='data'&&values.length<types.length?values:[]);
  },undefined,'primary-button');
  function sync() {
    const mode=selected();
    for(const field of [...formulas,...types])field.disabled=mode!=='data';
    basis.textContent=mode==='last'?label(['已用区域的右下角','Lower-right corner of the used range']):
      mode.startsWith('different')?label(['比较基准','Compare with'])+' · '+cell:'';
    locate.disabled=mode==='data'&&(!checked(formulas).length||!checked(types).length);
  }
  actions.append(locate,button(label(['关闭','Close']),close));
  pane.append(data,kinds,choices,basis,actions);
  pane.addEventListener('change',sync);
  pane.addEventListener('keydown',event=>{
    if (event.key==='Enter'&&!event.isComposing&&event.target instanceof HTMLInputElement){
      event.preventDefault();
      locate.click();
    }
  });
  sync();
  return {pane,focus:()=>radios.find(r=>r.checked)?.focus()};
}
