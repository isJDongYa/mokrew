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
import type { OfficePageImages, OfficePageSource } from '@mokrew/document/ui/office-workbench';
import { itemAt, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { prepareSheetOutput } from './sheet-print-output.js';

export async function renderOfficePageImages({ app, projection, name, read, resource, signal }: OfficePageSource): Promise<OfficePageImages> {
  const t = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const files: OfficePageImages['files'] = [];
  const details: string[] = [];
  const visible=records(object(projection.workbook).sheets).filter(s=>s.state!=='hidden'&&s.state!=='veryHidden'&&(!s.kind||s.kind==='worksheet'));
  if(!visible.length)throw new Error(t('没有可打印的工作表。','No printable sheets.'));
  const pages=await prepareSheetOutput({name,pages:[],scope:'workbook',current:itemAt(visible, 0),visible,
    read:async fields=>{
      const page=await read(fields);
      if(Number(page.count)>64||details.length>=64)throw new Error(t('每份最多导入 64 页。','Import up to 64 pages per file.'));
      const sheet=visible.find(s=>s.id===fields.sheet);
      const first=object(page.gridStart),last=object(page.gridEnd);
      const range=first.row===undefined?'':' · R'+first.row+'C'+first.column+'–R'+last.row+'C'+last.column;
      details.push(stringValue(sheet?.name)+' '+page.index+'/'+page.count+range+' · '+Math.round(Number(page.scale)*100)+'%');
      return page;
    },resource,t,signal},{scope:'workbook',format:'scan',color:'color',scale:2},signal);
  for(const page of pages){
    const base64=page.image?.split(',')[1];
    if (!base64) throw new Error(t('工作表图像生成失败','Could not render the worksheet image'));
    files.push({base64,width:page.width*.75,height:page.height*.75});
  }
  return { files, details };
}
