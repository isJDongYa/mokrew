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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

const name='xlsx-views-data-icons.xlsx';
const sheetId='workbook:sheet:1';
const guid='{ABCDEFBC-8555-4FFD-9CAC-644853637B57}';
const sessions=()=>installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');

export const xlsxDataIconFixtures=[{name, async create(path){
  const {createEmptyXlsxDocumentSession:blank}=await sessions();
  const s=blank(name);
  try {
    s.apply({kind:'sheet.setRichValue',sheetId,cell:'D2',richValue:{type:'Site',
      entries:[{key:'_DisplayString',valueType:'string',value:'North'},{key:'_Icon',valueType:'string',value:'City'}],
      fallback:{type:'string',value:'North'}}});
    s.apply({kind:'workbook.upsertCustomView',name:'Show icons',activeSheet:0,guid});
    s.apply({kind:'sheet.setCustomViews',sheetId,views:[{guid,showDataTypeIcons:true}]});
    writeFileSync(path,s.serialize(),{flag:'wx'});
  } finally {s.close();}
}}];

export async function checkXlsxDataIcons({project,openOffice,reopenSavedOffice,saveDocument,hit,shot,until,ui,evaluate,valueOf,resize}){
  const grid='.worksheet-grid',selector='select.worksheet-custom-views';
  const rendered=visible=>until(()=>evaluate(`(()=>{
    const cell=`+ui('.worksheet-window [data-cell="D2"]')+`;
    if(!cell || cell.querySelector(".worksheet-error-check") || !cell.textContent.includes("North")) return false;
    const badge=cell.querySelector(".worksheet-data-type-icon");
    if(!`+visible+`) return !badge;
    if(!badge || !badge.title.includes("City"))return false;
    const rect=badge.getBoundingClientRect(),text=cell.querySelector(".worksheet-cell-content").getBoundingClientRect();
    return rect.width>0 && rect.height>0 && rect.right<=text.left+1;
  })()`),'cell D2 icon visibility '+visible+' and text placement');
  await resize(1512,954);
  await openOffice(name,grid);
  await rendered(true);
  await shot('xlsx-icon-normal-visible');
  await hit('edit rich value worksheet','.document-mode[aria-label="编辑"]');
  await hit('open worksheet View tab','.document-ribbon [data-office-tab="view"]');
  await hit('hide native data type icons','.document-ribbon [aria-label="数据类型图标"]');
  await rendered(false);
  await shot('xlsx-icon-normal-hidden');
  await saveDocument();
  const {createXlsxDocumentSession:open}=await sessions();
  const s=open(name,readFileSync(join(project,name)));
  try {
    const sheet=s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'sheet',sheetId}}).xlsx;
    assert.equal(sheet.views.items[0].showDataTypeIcons,false);
    assert.equal(sheet.customViews.items[0].showDataTypeIcons,true);
  } finally {s.close();}
  await reopenSavedOffice(name,grid);await rendered(false);
  await valueOf(selector,guid);await rendered(true);
  await shot('xlsx-icon-custom-visible');
  await valueOf(selector,'');await rendered(false);
  await shot('xlsx-icon-restored-hidden');
  await resize(1280,900);
}
