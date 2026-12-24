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
import { readComparison } from './word-review-results.js';
import type { WordFileVersion } from '@mokrew/contracts/document-version';
import type { VersionPreview } from '@mokrew/document/ui/office-file-versions';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openWordComparison } from './word-compare-dialog.js';

export const wordVersionPreview: VersionPreview = ({ app, scope, content, active, body, actions, restore }) => {
  const local = (label: Caption) => officeLabel(app, label);
  const versions=element('div','word-local-versions');
  versions.setAttribute('role','group');
  versions.setAttribute('aria-label',local(['选择预览版本','Select version to preview']));
  const entries: {kind:'backup'|'disk'; title:Caption; file:WordFileVersion}[]=[];
  if (content.backup) entries.push({kind:'backup',title:['上次保存前备份','Backup before last save'],file:content.backup});
  if (content.disk.state==='available') entries.push({kind:'disk',title:['当前磁盘版本','Current disk version'],file:content.disk.file});
  let selected=entries[0];
  const choices=entries.map(entry=>{
    const name=local(entry.title);
    const item=button(name,()=>{
      selected=entry;
      for (const other of choices) other.setAttribute('aria-pressed',String(other===item));
      if(restore)restore.hidden=entry.kind!=='backup';
    });
    item.dataset.wordVersion=entry.kind;
    item.setAttribute('aria-pressed',String(selected===entry));
    const time=entry.file.modifiedAt ? new Date(entry.file.modifiedAt).toLocaleString(app.language) : '';
    item.append(element('small','muted',[time,entry.file.size+' B',entry.file.version.slice(0,12)].filter(Boolean).join(' · ')));
    return item;
  });
  versions.append(...choices);
  if(!content.backup)body.append(element('p','muted',local(['尚无上次保存前的本地备份。','No previous local backup is available.'])));
  if(choices.length){
    body.append(versions);
    let preview:ReturnType<typeof openWordComparison>|undefined;
    active.addEventListener('abort',()=>preview?.dispose(),{once:true});
    actions.prepend(textButton(local(['预览所选版本','Preview selected version']),()=>{
      if(!selected || active.aborted)return;
      const {kind,title,file}=selected;
      preview=openWordComparison(app,{
        title:['本地版本预览','Local version preview'],columns:[['当前编辑稿','Current draft'],title],
        editable:()=>false,
        read:(granularity,signal)=>app.api('document.preview',{
          ...scope,view:'compare-word-file-version',versionSource:kind,version:file.version,revision:content.revision,granularity,
        },signal).then(readComparison),
      });
    },'eye'));
  }
};
