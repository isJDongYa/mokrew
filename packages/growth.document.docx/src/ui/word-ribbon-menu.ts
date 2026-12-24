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
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { wordMenuChildren, type WordMenuEntry } from './word-native-menu.js';
import { wordTableMenu } from './word-table-menu.js';

export function wordMenuCommands(app: Workbench,
  { available, groupCommands, executeCommand }: ReturnType<typeof createOfficeRibbon>['commands']) {
  const homeEdit=new Set(['Cut','Copy','Paste','Undo','Redo','Delete','Select all','Find','Replace text','Go to','Paste special','Select']);
  const table=wordTableMenu(caption=>officeLabel(app,caption));
  const actions=available.flatMap(tab=>tab.groups.flatMap((group,index)=>{
    const buttons=groupCommands(group).filter(control=>control instanceof HTMLButtonElement);
    return buttons.flatMap((target):WordMenuEntry[]=>{
      const label=target.dataset.officeCommand;
      if(!label)return [];
      const caption=target.dataset.officeCommandId;
      const tabId=tab.id;
      const section=tabId==='home'?officeLabel(app,homeEdit.has(caption??'')?['编辑','Edit']:['格式','Format']):
        tabId==='table'||tabId==='table-style'?officeLabel(app,['表格','Table']):
        tabId==='view'?officeLabel(app,['视图','View']):tab.caption;
      if(table.collect(tabId,target,()=>executeCommand(tabId,index,label)))return [];
      const children=wordMenuChildren(target,section,control=>{
        if(buttons.includes(control)&&control.dataset.officeCommand)
          executeCommand(tabId,index,control.dataset.officeCommand);
      });
      return children??[{section,group:group.caption,label,disabled:target.matches(':disabled'),
        ...optionalField('checked', target.hasAttribute('aria-pressed')?target.getAttribute('aria-pressed')==='true':undefined),
        run:()=>executeCommand(tabId,index,label)}];
    });
  }));
  return [...table.entries(),...actions];
}
