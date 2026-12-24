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
import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const grid='.worksheet-grid';
const dialog='.workbook-package-dialog[open]';
const records=dialog+' .workbook-package-records';
const schema='.workbook-schema-dialog[open]';
const sheet='Formula checks';
const name=family=>'xlsx-90-'+family+'-calendar-lexicals.xlsx';
const families=['strict','transitional'];
export const xlsxCompatibilityLexicalFixtures=families.map(name);

export async function checkXlsxCompatibilityLexicals(context) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,
    savedChecklistSamples,ui,passed,gridValue,resize}=context;
  const ribbon='.document-ribbon:not([hidden])';
  const edit=async()=>{
    const editing=()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')');
    if(!await editing())await hit('enable worksheet editing tools','.document-mode[aria-label="编辑"]');
    await until(editing,'worksheet editing tools ready');
  };
  const close=selector=>hit('close workbook inspection',selector+' button[aria-label="关闭"]');
  const show=(selector,value)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const displays={
    // The grid formats these ISO values with the author's yyyy-mm-dd hh:mm style.
    strict:['1900-02-28 00:00','1900-03-01 00:00','1900-03-01 12:00'],
    transitional:['1900-02-28 00:00','1900-02-29 00:00','1900-03-01 12:00'],
  };

  async function action(label) {
    await hit('open File actions',ribbon+' .office-file-menu');
    await hit(label,'[role=menuitem][aria-label='+JSON.stringify(label)+']');
  }
  async function search(term) {
    await valueOf(dialog+' input[type=search]',term);
    await hit('search workbook compatibility details',dialog+' button[aria-label="查找"]');
  }
  async function pair(kind,key,value) {
    const test=`[...document.querySelectorAll(${JSON.stringify(records+' [data-compatibility-lexical='+JSON.stringify(kind)+'] dl')})]
       .some(detail=>[...detail.querySelectorAll('dt')].some(field=>field.textContent===${JSON.stringify(key)}
          &&field.nextElementSibling.textContent===${JSON.stringify(value)}))`;
    await until(()=>evaluate(test),'show '+key+' = '+value);
  }
  async function report(family,capture) {
    const strict=family==='strict';
    await action('检查工作簿封装');
    await hit('show authored lexical compatibility details',dialog+' [data-workbook-package-section="compatibility-lexicals"]');
    await pair('date-storage','t',strict?'d':'n');
    await pair('date-storage','display',displays[family][1]);
    await pair('date-storage','logical type',strict?'isoDate':'excel1900LeapDay');
    await pair('calculation-reference',strict?'r':'ref','D5');
    await pair('calculation-reference','t','true');
    await pair('file-sharing','readOnlyRecommended','true');
    await pair('file-sharing','userName','Survey archive');
    if (!strict) await pair('file-sharing','reservationPassword','legacy verifier');
    await pair('dynamic-filter','colId','1');
    await pair('dynamic-filter','hiddenButton','true');
    await pair('dynamic-filter','showButton','false');
    await pair('dynamic-filter',strict?'maxValIso':'maxVal',strict?'2026-02-19T00:00:00':'46072');
    await search(strict?'topEnd':'topRight');
    await pair('pivot-area','type',strict?'topEnd':'topRight');
    await show(records,'xl/pivotTables/compact-layout.xml');
    if (capture) await shot('checklist-xlsx-90-'+family+'-pivot-area');
    await search('Paper survey export');
    await show(records,'xl/calibration-connections.xml');
    await pair('text-source','characterSet','GBK');
    await pair('text-source','qualifier','singleQuote');
    await pair('text-source','delimiter','|');
    await pair('text-source','textField 2','DMY · 2');
    if (!strict) await pair('text-source','codePage','936');
    if (capture) await shot('checklist-xlsx-90-'+family+'-text-connection');
    await close(dialog);
  }

  await resize(1536,960);
  for (const family of families) {
    const filename=name(family);
    const path=join(project,filename);
    const original=unzipSync(readFileSync(path));
    if (family==='strict') {
      const source=new TextDecoder().decode(original['xl/worksheets/sheet1.xml']);
      for (const iso of ['1900-02-28T00:00:00','1900-03-01T00:00:00','1900-03-01T12:00:00'])
        assert.ok(source.includes(iso),iso);
    }
    await openOffice(filename,grid);
    await gridValue(sheet,'A1',family.toUpperCase()+' CALENDAR STORAGE');
    for (const [index,value] of displays[family].entries()) await gridValue(sheet,'ABC'[index]+'3',value);
    await shot('checklist-xlsx-90-'+family+'-calendar-grid');
    await edit();
    await report(family,true);
    await hit('open page layout to change a native page setting',ribbon+' [role=tab][aria-label="页面"]');
    const printLines=ribbon+' button[aria-label="打印网格线"]';
    await hit('enable native print gridlines without touching cell caches',printLines+'[aria-pressed="false"]');
    await until(()=>evaluate(ui(printLines)+'?.getAttribute("aria-pressed")==="true"'),'show pending native print setting');
    await saveDocument();
    const saved=unzipSync(readFileSync(path));
    for (const part of ['xl/calendar-order.xml','xl/workbook.xml','xl/calibration-connections.xml','xl/pivotTables/compact-layout.xml'])
      assert.deepEqual(original[part],saved[part],part);
    const savedSheet=new TextDecoder().decode(saved['xl/worksheets/sheet1.xml']);
    assert.match(savedSheet,/printOptions [^>]*gridLines="1"/u);
    const row=xml=>xml.match(/<x:row [^>]*r="3"[^>]*>.*?<\/x:row>/su)?.[0];
    assert.ok(row(savedSheet));
    assert.equal(row(savedSheet),row(new TextDecoder().decode(original['xl/worksheets/sheet1.xml'])));
    await reopenSavedOffice(filename,grid);
    for (const [index,value] of displays[family].entries()) await gridValue(sheet,'ABC'[index]+'3',value);
    await edit();
    await report(family,false);
    await action('验证 XML 模式');
    await show(schema+' [role=status]','模式验证通过');
    await shot('checklist-xlsx-90-'+family+'-schema-reopened');
    await close(schema);
    await toggleMax(false);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(path,join(savedChecklistSamples,'xlsx-90-desktop-'+family+'-reopened.xlsx'));
    }
  }
  passed('XLSX-P279','XLSX-P280','XLSX-P281','XLSX-P282','XLSX-P283','XLSX-P285','XLSX-P286');
}
