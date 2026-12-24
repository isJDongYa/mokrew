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
import { downloadSheetCopy } from './sheet-copy-download.js';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {selectField} from './sheet-local-panels.js';
import { pictureBitmap } from '@mokrew/workbench/ui/picture';
import { compress, pictureBytes, type Encoded } from './sheet-picture-processing.js';

type Read=(request:Fields)=>Promise<Fields>;
const kb=(n:unknown)=>(Number(n)/1024).toFixed(2)+' KB';
const view='sheet-compressed-copy';
export function sheetCompressCopy(tools:OfficeTools,read:Read):MenuAction{
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const label=t('压缩工作簿','Compress workbook');
  return {label,run:()=>{
    const dialog=element('dialog','sheet-settings');
    dialog.setAttribute('aria-label',label);
    dialog.style.inlineSize='min(440px,94vw)';
    const body=element('div','sheet-local-body'),footer=element('div','sheet-settings-actions');
    const mode=selectField(t('压缩方式','Method'),[['quality',t('按品质','Quality')],['size',t('按体积','Size')],
      ['custom',t('自定义','Custom')],['keep',t('无损打包','Lossless')]],'quality');
    const preset=selectField(t('图片品质','Image quality'),[['high',t('高品质','High')],['mid',t('中品质','Medium')],['low',t('低品质','Low')]],'mid');
    const quality=input(t('品质百分比','Quality percent'),'80','number');
    const scale=input(t('分辨率百分比','Resolution percent'),'60','number');
    const limit=input(t('目标体积 KB','Target KB'),'','number');
    for(const ctrl of [quality,scale]){ctrl.min='1';ctrl.max='100'}
    limit.min='0.01';limit.step='0.01';
    const info=element('div','muted'),status=element('div','muted'),details=element('div','sheet-local-body');
    status.setAttribute('role','status');
    let ticket=0,plan:Fields|undefined;
    const apply=button(t('另存为副本','Save a copy'),()=>{
      const job=plan;
      if(!job)return;
      apply.disabled=true;body.inert=true;
      void read({...job,export:true}).then(output=>{
        if(!dialog.open)return;
        if(!output.base64)throw Error(t('请重新预览','Preview again'));
        downloadSheetCopy(String(output.filename),String(output.base64));
        dialog.close();
      }).catch((e: unknown)=>{status.textContent=String(e);body.inert=false});
    },undefined,'primary-button');
    const refresh=async()=>{
      const id=++ticket;
      const current=()=>dialog.open&&id===ticket;
      apply.disabled=true;plan=undefined;details.replaceChildren();
      if(preset.parentElement)preset.parentElement.hidden=mode.value!=='quality';
      for(const ctrl of [quality,scale])if(ctrl.parentElement)ctrl.parentElement.hidden=mode.value!=='custom';
      if(limit.parentElement)limit.parentElement.hidden=mode.value!=='size';
      status.textContent=t('正在计算副本体积…','Estimating size…');
      const data=await read({view,inspect:true});
      if(!current())return;
      const {expected}=data;
      const items=records(data.pictures);
      const total=Number(data.originalSize),media=Number(data.mediaBytes);
      info.textContent=kb(total)+' · '+items.length+t(' 张可处理的浮动图片，',' eligible pictures, ')+kb(media);
      if(!limit.value&&mode.value!=='size')limit.value=(total*.8/1024).toFixed(2);
      const size=mode.value==='size'?Math.floor(Number(limit.value)*1024):0;
      if(mode.value==='size'&&size<1)throw Error(t('请填写目标体积','Enter a target size'));
      const custom=mode.value==='custom';
      const ratio=custom?Number(scale.value)/100:mode.value==='size'?1:preset.value==='high'?.85:preset.value==='mid'?.5:.3;
      const q=custom?Number(quality.value)/100:preset.value==='high'?.92:preset.value==='low'?.55:.8;
      if(!(ratio>0&&ratio<=1&&q>0&&q<=1))throw Error(t('百分比须在 1 到 100 之间','Enter percentages from 1 to 100'));
      const replacements:Fields[]=[],cache=new Map<string,Encoded|null>();
      let skipped=0;
      if(mode.value!=='keep')for(const item of items){
        const {sheetId,drawingId}=item,key=String(item.media);
        if(!cache.has(key)){
          const payload=await read({view:'sheet-picture-source',sheetId,drawingId,expected});
          if(!current())return;
          const base64=stringValue(payload.base64),mime=stringValue(payload.mime);
          const bitmap=await pictureBitmap(decodeBase64(base64),mime).catch(()=>null);
          if(!bitmap){cache.set(key,null);skipped++;continue}
          try{
            const target=size?Math.max(1,Math.floor(Number(item.size)*(size-total+media)/media)):0;
            const out=compress({bitmap,base64,mime},{dpi:96*ratio,quality:q,target});
            const smaller=pictureBytes(out)<Number(item.size);
            cache.set(key,smaller?out:null);
            if(smaller)details.append(element('div','',String(item.name)+' · '+bitmap.width+'×'+bitmap.height+' → '+out.width+'×'+out.height));
          }finally{bitmap.close()}
        }
        const value=cache.get(key);
        if(value)replacements.push({sheetId,drawingId,mimeType:value.mime,dataBase64:value.base64});
      }
      if(!current())return;
      const request={view,expected,replacements};
      const result=await read(request);
      if(!current())return;
      const after=Number(result.compressedSize);
      status.textContent=kb(total)+' → '+kb(after)+(skipped?t(' · 跳过 ',' · Skipped ')+skipped:'');
      if(after>=total){status.textContent+=t(' · 当前无可压缩空间',' · No space to save');return}
      if(size&&after>size){status.textContent+=t(' · 无法达到目标体积',' · Above target size');return}
      plan=request;apply.disabled=false;
    };
    const update=()=>{
      const id=ticket+1;
      void refresh().catch((e: unknown)=>{if(id===ticket)status.textContent=String(e)});
    };
    for(const control of [mode,preset,limit,quality,scale])control.oninput=update;
    body.append(info,...[mode,preset,limit,quality,scale].map(ctrl=>field(ctrl.ariaLabel??'',ctrl)),details,status,
      element('div','muted',t('按品质或体积缩小静态 PNG、JPEG 图片。无损打包保留原图。仅保存新副本。','Quality and size may reduce PNG and JPEG resolution. Lossless keeps originals. Saves a new copy.')));
    footer.append(button(t('取消','Cancel'),()=>dialog.close()),button(t('重新预览','Preview again'),update),apply);
    dialog.append(element('h3','',label),body,footer);
    dialog.onclose=()=>{ticket++;dialog.remove()};document.body.append(dialog);dialog.showModal();update();
  }};
}
