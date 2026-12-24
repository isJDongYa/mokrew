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
import { abortReason } from './slide-inputs.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { object } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function confirmSlideTextFit(app: Workbench, plan: Fields, signal: AbortSignal) {
  signal.throwIfAborted();
  const local=(caption:Caption)=>officeLabel(app,caption);
  const size=(bounds:Fields)=>[bounds.width,bounds.height].map(n=>(Number(n)/360000).toFixed(2)).join(' × ');
  const title=local(['核对文字与框尺寸','Review text and frame size']);
  const dialog=element('dialog','slide-text-fit-dialog');
  dialog.setAttribute('aria-label',title);
  const choices=element('div','office-row');
  const result=element('p');
  result.setAttribute('aria-live','polite');
  const note=element('p');
  const accept=button(local(['调整并提交','Resize and apply']),()=>dialog.close('adjust'),undefined,'primary');
  const proposed=object(plan.proposed);
  const bounds=object(proposed.resize).bounds;
  const changed=!!plan.combined && !!bounds;
  accept.disabled=!changed;
  accept.hidden=!changed;
  note.hidden=!changed;
  if (changed) {
    result.textContent=size(object(proposed.original))+' → '+size(object(bounds))+' cm';
    note.textContent=local(['文字和框尺寸将一起保存到编辑历史。','Text and frame size will form one undo step.']);
  } else {
    result.textContent=proposed.temporary
      ? local(['当前使用替代字体，保留原尺寸。','A fallback font is in use. Keep the original size.'])
      : local(['当前排版无需调整或无法确认新尺寸。','The current layout needs no adjustment or the new size cannot be verified.']);
  }
  dialog.append(element('strong','',title),result,note);
  return new Promise<'adjust'|'text'|'cancel'>((resolve,reject)=>{
    const abort=()=>dialog.close('cancel');
    const close=()=>{
      signal.removeEventListener('abort',abort);
      dialog.remove();
      if(signal.aborted) reject(abortReason(signal));
      else resolve(dialog.returnValue==='adjust' && !accept.disabled?'adjust':dialog.returnValue==='text'?'text':'cancel');
    };
    choices.append(button(local(['保留草稿','Keep draft']),abort),
      button(local(['只提交文字','Apply text only']),()=>dialog.close('text')),accept);
    dialog.append(choices);
    document.body.append(dialog);
    dialog.addEventListener('close',close,{once:true});
    signal.addEventListener('abort',abort,{once:true});
    dialog.showModal();
  });
}
