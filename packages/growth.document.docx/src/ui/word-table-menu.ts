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
import { optionalField } from '@mokrew/contracts/field-values';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { WordMenuEntry } from './word-native-menu.js';

// The ribbon and the document menu share the same typed action objects.
// Stable keys, rather than translated captions or option indexes, identify
// individual actions within a submenu.
const items=new WeakMap<HTMLButtonElement,ReadonlyMap<string,MenuAction>>();
export function wordTableSubmenu(tools:OfficeTools,caption:Caption,glyph:string,actions:readonly (readonly [string,MenuAction])[]){
  const button=tools.menu(caption,glyph,actions.map(([,entry])=>entry));
  items.set(button,new Map(actions));
  return button;
}

const insert:Caption=['插入','Insert'],remove:Caption=['删除','Delete'],select:Caption=['选择','Select'];
const split:Caption=['拆分表格','Split table'],compute:Caption=['快速计算','Quick calculation'];
const fit:Caption=['自动调整','AutoFit'],convert:Caption=['转换','Convert'];
type Command=[Caption|undefined,Caption,string,string?];
const commands:Command[]=[
  [insert,['表格…','Table…'],'Table'],
  [insert,['在上方插入行','Rows above'],'Insert row above'],
  [insert,['在下方插入行','Rows below'],'Insert row below'],
  [insert,['在左侧插入列','Columns left'],'Insert column left'],
  [insert,['在右侧插入列','Columns right'],'Insert column right'],
  [insert,['单元格…','Cells…'],'Insert or delete cells'],
  [remove,['表格','Table'],'Delete rows or columns','table'],
  [remove,['列','Column'],'Delete column'],
  [remove,['行','Row'],'Delete row'],
  [remove,['单元格…','Cells…'],'Delete rows or columns','shift'],
  [select,['表格','Table'],'Select table parts','table'],
  [select,['列','Column'],'Select table parts','column'],
  [select,['行','Row'],'Select table parts','row'],
  [select,['单元格','Cell'],'Select table parts','cell'],
  [undefined,['合并单元格','Merge cells'],'Merge cells'],
  [undefined,['拆分单元格…','Split cell…'],'Split cell'],
  [split,['按行拆分','At row'],'Split table'],
  [split,['按列拆分','At column'],'Split at column'],
  [undefined,['公式…','Formula…'],'Table formula'],
  [compute,['求和','Sum'],'Quick calculation','SUM'],
  [compute,['平均值','Average'],'Quick calculation','AVERAGE'],
  [compute,['最大值','Maximum'],'Quick calculation','MAX'],
  [compute,['最小值','Minimum'],'Quick calculation','MIN'],
  [fit,['表格自动布局','AutoFit options'],'AutoFit'],
  [fit,['根据窗口调整表格','Fit to window'],'AutoFit','window'],
  [fit,['根据内容调整表格','Fit to contents'],'AutoFit','contents'],
  [fit,['行列互换','Transpose table'],'Transpose table'],
  [fit,['平均分布各行','Distribute rows'],'Distribute rows'],
  [fit,['平均分布各列','Distribute columns'],'Distribute columns'],
  [undefined,['标题行重复','Repeat header row'],'Repeat header row'],
  [undefined,['斜线表头…','Diagonal header…'],'Edit diagonal header'],
  [convert,['文本转换成表格…','Text to table…'],'Convert text to table'],
  [convert,['表格转换成文本…','Table to text…'],'Convert table to text'],
  [undefined,['表格属性…','Table properties…'],'Table properties'],
];
const ids=new Set(commands.map(([, ,id])=>id));

export function wordTableMenu(label:(caption:Caption)=>string) {
  const controls=new Map<string,{button:HTMLButtonElement;run:()=>void}>();
  const section=label(['表格','Table']);
  return {
    collect(tab:string,button:HTMLButtonElement,run:()=>void) {
      const id=button.dataset.officeCommandId;
      const local=tab==='table'||tab==='table-style';
      if(!id||!ids.has(id)||!local&&!(tab==='insert'&&id==='Table'||tab==='home'&&id==='Convert text to table'))return false;
      if(!controls.has(id))controls.set(id,{button,run});
      return local;
    },
    entries():WordMenuEntry[]{
      return commands.map(([parent,name,id,choice])=>{
        const control=controls.get(id);
        const action=control&&choice?items.get(control.button)?.get(choice):undefined;
        const disabled=!control||control.button.matches(':disabled')||!!choice&&(!action||!!action.disabled);
        const pressed=control?.button.getAttribute('aria-pressed');
        return {section,...optionalField('group', parent?label(parent):undefined),label:label(name),disabled,
          ...optionalField('checked', action?.checked??(pressed==='true'||pressed==='false'?pressed==='true':undefined)),
          run:()=>{if(!disabled)(action??control)?.run()}};
      });
    },
  };
}
