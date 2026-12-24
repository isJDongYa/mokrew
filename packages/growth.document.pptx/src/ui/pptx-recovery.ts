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
import { finite, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readRecoveredPresentation = reader(optional(shape({path: text, parts: finite, slides: finite})), 'document.recoverPptx');

export function offerPresentationRecovery(app:Workbench, name:string, source:string, diagnostic:string,
  scope:Record<string,unknown>, open:(path:string)=>Promise<void>) {
  const label=(caption:Caption)=>officeLabel(app,caption);
  const title=label(['演示文稿目录损坏','Damaged presentation directory']);
  const dialog=element('dialog','pdf-scan-preview pdf-signing-dialog presentation-recovery-dialog');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const heading=element('div','pdf-signatures-heading');
  heading.append(element('strong','',title),element('small','muted',name));
  const dismiss=()=>dialog.close();
  header.append(heading,button(label(['关闭','Close']),dismiss,'x'));
  const body=element('div','pdf-signing-body');
  const panel=element('div','pdf-signing-form');
  const hint=label(['可尝试从完整部件重建 ZIP 目录。检查通过后只写入新副本，不改动原件。',
    'Try rebuilding the ZIP directory from intact entries. Only a verified new copy will be written. The original stays unchanged.']);
  const cancel=textButton(label(['取消','Cancel']),dismiss,'x');
  const saveLabel=label(['恢复并另存副本','Recover a copy']);
  const save=textButton(saveLabel,()=>{
    const workspace=typeof scope.workspace==='string'?scope.workspace:undefined;
    let result:{path:string;parts:number;slides:number}|undefined;
    openPathPicker(app,{kind:'save',title:saveLabel,accept:app.tr('save'),...optionalField('workspace', workspace),
      name:name.replace(/\.pptx$/iu,label(['-恢复副本.pptx','-recovered.pptx'])),path:source,
      confirm:async ([path])=>{ result=readRecoveredPresentation(await app.api('document.recoverPptx',{...scope,source,path})); },
      accepted:async()=>{
        if (!result) return;
        dismiss();
        app.refreshFiles([result.path]);
        await open(result.path);
        app.alert(label(['已恢复 '+result.slides+' 页、'+result.parts+' 个部件，原件未改动。',
          'Recovered '+result.slides+' slides and '+result.parts+' parts. The original is unchanged.']));
      }});
  },'save','primary-button');
  panel.append(element('p','',hint),element('small','muted',diagnostic),save,cancel);
  body.append(panel);
  dialog.append(header,body);
  dialog.addEventListener('close',()=>dialog.remove(),{once:true});
  document.body.append(dialog);
  dialog.showModal();
  cancel.focus();
}
