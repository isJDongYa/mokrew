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
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { element, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordEditingContext } from './word-editing.js';

export function wordTemplateMenu(context: WordEditingContext, wordFileReturn: () => () => void) {
  const {app, tab} = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  const defaultTemplateKey=app.storage(':word-default-template:'+(tab.workspaceId??''));
  function wordDefaultTemplates():MenuAction[]{
    if(!app.localRuntime)return [];
    const path=localStorage.getItem(defaultTemplateKey);
    const actions:MenuAction[]=[{
      label:local(['从默认模板新建','New from default template']),icon:'file-plus',disabled:!path,
      ...optionalField('disabledReason', !path?local(['请先通过“本机上的模板”设定默认模板。','Choose a default in Templates on this computer first.']):undefined),
      run:()=>app.act(async()=>{
        if(!path || localStorage.getItem(defaultTemplateKey)!==path)return;
        await context.commitInline();await context.pending;
        if(!context.lifetime.aborted && context.document?.format==='docx')await app.newWordDraft(tab,undefined,path);
      }),
    }];
    if(path)actions.push({label:local(['清除默认模板','Clear default template']),icon:'x',
      run:()=>{if(localStorage.getItem(defaultTemplateKey)===path)localStorage.removeItem(defaultTemplateKey)}});
    return actions;
  }
  function wordTemplateChoice():MenuAction {
    const label=local(['本机上的模板…','Templates on this computer…']);
    return {label,icon:'file-text',run:()=>{
      const cancelled=wordFileReturn();
      const extra=element('label','word-default-template');
      const setDefault=input(local(['设为当前工作区的默认模板','Set as default for this workspace']),'','checkbox');
      extra.append(setDefault,setDefault.ariaLabel ?? '');
      openPathPicker(app,{
        kind:'file',title:label,accept:local(['新建','Create']),...optionalField('workspace', tab.workspaceId),
        ...optionalField('path', tab.localFile),accepts:name=>/\.dotx$/iu.test(name),cancelled,...optionalField('extra', app.localRuntime?extra:undefined),
        confirm:async ([path])=>{
          await context.commitInline();await context.pending;
          if(context.lifetime.aborted || context.document?.format!=='docx')return;
          const created=await app.newWordDraft(tab,undefined,path);
          if(created && setDefault.checked && app.localRuntime)localStorage.setItem(defaultTemplateKey,path);
        },
      });
    }};
  }
  return { choice: wordTemplateChoice, defaults: wordDefaultTemplates };
}
