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
import { element } from '@mokrew/workbench/ui/elements';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { OfficePasteMode } from '@mokrew/document/ui/office-clipboard';
import { flag, openWordSettings } from './word-settings.js';

export const wordPasteChoices = [
  ['source',['保留源格式','Keep source formatting']],
  ['destination',['匹配目标格式','Match destination formatting']],
  ['plain',['仅保留文本','Keep text only']],
] as const;

// These defaults belong to the local editor. An open document keeps its own
// paper tint and the paste menu reads the current preference on every use.
export function wordPreferences(app: Workbench) {
  const pasteKey = app.storage(':docx-default-paste');
  const toneKey = app.storage(':docx-default-paper-tone');
  const tone = () => localStorage.getItem(toneKey)==='warm' ? 'warm' : 'original';
  const paste = (): OfficePasteMode => {
    const value = localStorage.getItem(pasteKey);
    return value==='plain' || value==='destination' ? value : 'source';
  };
  const setPaste = (mode: OfficePasteMode) => localStorage.setItem(pasteKey, mode);
  function open(tools: OfficeTools, owner: HTMLElement, restore: () => void) {
    openWordSettings(tools, owner, ['文字偏好设置','Word preferences'], [
      {name:['显示','Display'], fields:[
        flag('warm',['新打开文稿默认启用护眼模式','Tint paper in newly opened documents'],tone()==='warm'),
      ]},
      {name:['编辑','Editing'], fields:[
        {key:'paste',title:['默认粘贴方式','Default paste mode'],value:paste(),options:wordPasteChoices},
      ]},
    ], (draft,changed) => {
      if(changed.has('warm'))localStorage.setItem(toneKey,draft.warm==='true'?'warm':'original');
      if(changed.has('paste')) {
        const choice=wordPasteChoices.find(([key])=>key===draft.paste);
        if(choice)setPaste(choice[0]);
      }
      return undefined;
    }, (preview,draft) => {
      const sample=element('div','word-preference-sheet');
      sample.dataset.wordPaperTone=draft.warm==='true'?'warm':'original';
      const text=element(draft.paste==='plain'?'span':'strong','',tools.label(['粘贴示例','Paste example']));
      if(draft.paste==='source')text.style.color='#23589e';
      sample.append(text);
      const scope=tools.label(['仅保存在本机。护眼模式不影响打印，粘贴偏好适用于所有文字文稿。',
        'Saved on this device. Paper tint does not affect printing. The paste mode applies to all word documents.']);
      preview.replaceChildren(sample,element('span','muted',scope));
    },restore);
  }
  return {tone,paste,setPaste,open};
}
