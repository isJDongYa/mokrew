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
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordEditorHost } from './word-editor.js';

export function wordFinalNotice(shell: WordEditorHost, canMarkFinal: () => boolean, finalized: () => boolean, finalProperty: () => {name?: unknown} | undefined) {
  const { app, host, tab, commitInput, switchDocumentMode, applyCommand } = shell;
  const local = (caption: Caption) => officeLabel(app, caption);
  const finalBanner=element('div','word-final-banner');
  finalBanner.hidden=true;
  finalBanner.setAttribute('role','status');
  const continueEditing=button(officeLabel(app,['继续编辑','Edit anyway']),()=>finalPrompt(false),undefined,'flat-button');
  finalBanner.append(element('span','',officeLabel(app,['此文档已标记为定稿，继续编辑将移除定稿标记。','Marked as final. Editing will remove this mark.'])),continueEditing);
  host.prepend(finalBanner);
  function finalPrompt(mark:boolean) {
    if (shell.document?.format!=='docx'||!canMarkFinal()||host.querySelector('dialog.word-final-prompt[open]')) return;
    const owner=shell.document.id;
    const dialog=element('dialog','editor-close-dialog word-final-prompt');
    const title=local(mark?['标记为定稿','Mark as final']:['继续编辑','Edit anyway']);
    dialog.setAttribute('aria-label',title);
    const actions=element('div','actions');
    const cancel=button(app.tr('cancel'),()=>dialog.close(),undefined,'flat-button');
    actions.append(cancel,button(title,()=>{
      dialog.close();
      app.act(async()=>{
        if (shell.document?.id!==owner || !canMarkFinal()) return;
        if (shell.document.mode==='read') await switchDocumentMode();
        else await commitInput(true);
        await shell.pending;
        if (shell.document?.id!==owner || shell.document.mode!=='edit' || !canMarkFinal() || mark===finalized()) return;
        await applyCommand({command:{kind:'word.setCustomProperty',name:finalProperty()?.name??'_MarkAsFinal',
          ...(mark?{valueType:'bool',value:true}:{remove:true})}});
      });
    },undefined,'primary-button'));
    dialog.append(element('header','',title),element('p','muted',shell.document.name),element('p','',local(mark?
      ['保存后，打开文档时会提示已定稿。任何有编辑权限的人都可以移除此标记。','Save to show a final notice on open. Anyone with editing rights can remove it.']:
      ['仅移除定稿标记，密码和限制编辑设置继续有效。','Remove the final mark. Passwords and editing restrictions remain in effect.'])),actions);
    host.append(dialog);
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});
    dialog.showModal();
    cancel.focus();
  }
  return {
    prompt: finalPrompt,
    sync() {
      finalBanner.hidden = !finalized();
      continueEditing.disabled = !!tab.readOnly;
    },
  };
}
