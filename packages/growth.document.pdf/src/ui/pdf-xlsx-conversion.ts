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
import { downloadFile } from '@mokrew/workbench/ui/download';
import { button, element } from '@mokrew/workbench/ui/elements';
import { isList, numeric, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function showPdfXlsxConversion(app:Workbench,result:Fields,lifetime:AbortSignal) {
  if(lifetime.aborted) return;
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('PDF 表格转 Excel','PDF tables to Excel');
  const preview=element('dialog','pdf-scan-preview pdf-xlsx-conversion');
  preview.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>preview.close(),'x'));
  const tools=element('div','pdf-pptx-conversion-tools');
  const choose=element('select');
  choose.setAttribute('aria-label',local('转换后的工作表','Converted worksheets'));
  const sheets=records(result.worksheets);
  choose.append(...sheets.map((sheet,index)=>new Option(stringValue(sheet.name),String(index))));
  const save=button(local('下载 XLSX','Download XLSX'),()=>app.act(async()=>{
    const blob=await app.resourceBlob(stringValue(result.resource));
    if(preview.open && !lifetime.aborted) downloadFile(blob,stringValue(result.filename));
  }),'download');
  save.append(element('span','',local('下载 XLSX','Download XLSX')));
  tools.append(choose,save);
  const layout=element('div','pdf-xlsx-conversion-layout');
  const skipped=records(result.warnings);
  if(skipped.length) {
    const notices=element('ul','pdf-xlsx-source-warnings');
    notices.setAttribute('aria-label',local('待复核的原文位置','Source regions to review'));
    for(const issue of skipped) {
      const page=String(numeric(issue.page));
      const region=isList(issue.rect)?' ['+issue.rect.join(', ')+']':'';
      notices.append(element('li','',local('第 '+page+' 页'+region+' 未识别出可靠表格，已跳过。',
        'Page '+page+region+' skipped. No reliable table detected.')));
    }
    layout.append(notices);
  }
  const report=element('p','pdf-xlsx-continuation');
  report.setAttribute('role','status');
  layout.append(report);
  const table=element('table','pdf-xlsx-conversion-grid');
  layout.append(table);
  function show() {
    const sheet=sheets[Number(choose.value)];
    if(!sheet) return;
    const skippedRows=numeric(sheet.omittedHeaders);
    report.hidden=!skippedRows;
    report.textContent=skippedRows?local(
      '已合并第 '+sheet.page+' 至 '+sheet.lastPage+' 页续表，省略 '+skippedRows+' 行重复表头。',
      'Joined tables on pages '+sheet.page+' to '+sheet.lastPage+'. Omitted '+skippedRows+' repeated header rows.'):'';
    table.setAttribute('aria-label',stringValue(sheet.name));
    const cells=new Map(records(sheet.data).map(cell=>[
      numeric(cell.row)+':'+numeric(cell.column),cell,
    ]));
    const merges=new Map<string,Fields>();
    const covered=new Set<string>();
    for(const range of records(sheet.merges)) {
      const startRow=numeric(range.startRow),startColumn=numeric(range.startColumn);
      merges.set(startRow+':'+startColumn,range);
      for(let r=startRow;r<=numeric(range.endRow);r++) for(let c=startColumn;c<=numeric(range.endColumn);c++) {
        if(r!==startRow || c!==startColumn) covered.add(r+':'+c);
      }
    }
    const body=element('tbody');
    for(let r=1;r<=numeric(sheet.rows);r++) {
      const row=element('tr');
      for(let c=1;c<=numeric(sheet.columns);c++) {
        const key=r+':'+c;
        if(covered.has(key)) continue;
        const value=cells.get(key);
        const cell=element(value?.bold===true?'th':'td','',value?.value==null?'':String(value.value));
        cell.dataset.pdfConversionCell=key;
        if(typeof value?.value==='number') cell.dataset.number='';
        const merge=merges.get(key);
        if(merge) {
          cell.rowSpan=numeric(merge.endRow)-r+1;
          cell.colSpan=numeric(merge.endColumn)-c+1;
        }
        row.append(cell);
      }
      body.append(row);
    }
    table.replaceChildren(body);
  }
  choose.addEventListener('change',show);
  show();
  preview.append(header,tools,layout);
  const cancel=()=>preview.close();
  lifetime.addEventListener('abort',cancel,{once:true});
  preview.addEventListener('close',()=>{
    lifetime.removeEventListener('abort',cancel);
    preview.remove();
  },{once:true});
  document.body.append(preview);
  preview.showModal();
}
