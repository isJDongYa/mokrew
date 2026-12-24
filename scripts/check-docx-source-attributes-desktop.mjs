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
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename='docx-102-harbor-source-register.docx';
const bad='docx-95-strict-invalid-lexicals.docx';
const paper='.document-body .office-page[data-document-page="1"]:not(.word-measure):not([hidden])';
const dialog='.office-inspection-dialog[open]';
const view=dialog+' .word-source-attributes:not([hidden])';
const part=view+' select';
const term=view+' input[type="search"]';
const row=name=>view+' [data-word-source-attribute="'+name+'"]';
const amendment='The original station attributes were checked before archive handover.';
const documentPart='word/document.xml', customPart='fieldNotes/west-survey.xml';
const authorValue="'  North bank &amp; survey &#x5B;A&#x5D;  '";
const savedValue='"  North bank &amp; survey [A]  "';
const addon='urn:echoink:sample:tidal-record';
export const wordSourceAttributeFixtures=[filename,bad];

export async function checkDocxSourceAttributes(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,click,valueOf,toggleMax,project,savedChecklistSamples,
    ui,waitForForm,passed }=context;
  const path=join(project,filename);
  const original=unzipSync(readFileSync(path));
  const inside=(selector,value)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'display '+value);
  const openTool=async()=>{
    await hit('open File for the active Word ribbon','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('open the Word document inspector','[role=menuitem][aria-label="检查文档"]');
    await hit('show the raw XML attribute view',dialog+' button[aria-label="源 XML 属性"]');
    await until(()=>evaluate(ui(part)+'?.value === '+JSON.stringify(documentPart)),'list XML parts with the main story selected');
  };
  const closeTool=()=>hit('close the Word document inspector',dialog+' button[aria-label="关闭"]');
  const filter=async query=>{
    await valueOf(term,query);
    await hit('search within the selected XML part',view+' button[aria-label="查找"]:not(:disabled)');
  };
  const selectPart=async path=>{
    await valueOf(part,path);
    await until(()=>evaluate(ui(part)+'?.value === '+JSON.stringify(path)),'select '+path);
  };
  const checkStation=async(raw,zip)=>{
    await filter('@record:station &amp;');
    const station=row('record:station');
    await until(()=>evaluate(ui(station+' .word-source-value')+'?.textContent === '+JSON.stringify(raw)),
      'paint the exact authored quotes, whitespace, entities, and source value');
    await click(station+' summary');
    for (const [selector,value] of [
      ['.word-source-owner','{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p'],
      ['.word-source-qname','{'+addon+'}station'],['.word-source-part',documentPart],
      ['.word-source-occurrence','1'], ['.word-source-path','/w:document[1]/w:body[1]/w:p[1]'],
    ]) await inside(station+' '+selector,value);
    const source=Buffer.from(zip[documentPart]).toString();
    const start=source.indexOf('record:station=');
    const lines=source.slice(0,start).split(/\r\n|\r|\n/u);
    await inside(station+' .word-source-position','第 '+lines.length+' 行 · 第 '+(lines.at(-1).length+1)+' 列');
  };

  await openOffice(filename,paper);
  await inside(paper,'Harbor instrument source register');
  await shot('checklist-docx-102-original-document');
  await hit('enter native Word edit mode','.document-mode[aria-label="编辑"]');
  await openTool();
  await hit('show another packed page of attributes',view+' button[aria-label="下页"]:not(:disabled)');
  await inside(view+' .word-source-pager','33–');
  await checkStation(authorValue,original);
  await shot('checklist-docx-102-exact-authored-attribute');
  await filter('/w:tab[2] @w:pos');
  await inside(row('w:pos')+' .word-source-value','1440');
  await click(row('w:pos')+' summary');
  await inside(row('w:pos')+' .word-source-occurrence','2');
  await selectPart(customPart);
  await filter('@record:empty');
  await inside(row('record:empty')+' .word-source-value','""');
  await filter('@record:sequence');
  const sequence=row('record:sequence');
  await hit('show the complete sequence attribute',sequence+' button[aria-label="查看完整原文"]');
  const chunk=sequence+' .word-source-chunks pre';
  await until(()=>evaluate(ui(chunk)+'?.textContent.length === 4095'),'load a lossless segment that ends before the surrogate pair');
  await hit('read the next complete XML value segment',sequence+' button[aria-label="下段值"]:not(:disabled)');
  await until(()=>evaluate(ui(chunk)+'?.textContent.startsWith("🚢")'),'display the original Unicode character at the segment boundary');
  await inside(chunk,'&amp;end');
  await shot('checklist-docx-102-long-xml-attribute');
  await closeTool();

  await hit('open the native Word insert ribbon','[role=tab][aria-label="插入"]');
  await hit('insert a native review paragraph','.document-ribbon button[aria-label="插入段落"]');
  await until(()=>evaluate('Boolean('+ui('.form-popover textarea')+')'),'show the native paragraph edit fields');
  await valueOf('.form-popover textarea',amendment);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  const d=localDocxDriver(context);
  const verify=n=>until(async ()=>(await d.word()).blocks.filter(b=>b.text===amendment).length===n,'inspection paragraph count '+n);
  await verify(1);
  await d.history('撤销');await verify(0);
  await d.history('重做');await verify(1);
  await saveDocument();
  const saved=unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(original).filter(key=>!Buffer.from(original[key]).equals(Buffer.from(saved[key]))),[documentPart]);
  await reopenSavedOffice(filename,paper);
  await inside(paper,amendment);
  await shot('checklist-docx-102-reopened-document');
  await hit('open editor to inspect the persisted source','.document-mode[aria-label="编辑"]');
  await openTool();
  await checkStation(savedValue,saved);
  await shot('checklist-docx-102-reopened-attribute');
  await closeTool();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'docx-102-source-inspected-and-reopened.docx'));
  }
  await toggleMax(false);

  await openOffice(bad,paper);
  if (!await evaluate('Boolean('+ui('.document-ribbon:not([hidden]) .office-file-menu')+')'))
    await hit('open native editor on invalid Strict specimen','.document-mode[aria-label="编辑"]');
  await openTool();
  await filter('601% @w:val');
  await inside(row('w:val')+' .word-source-value','601%');
  await hit('validate the currently inspected XML part',view+' button[aria-label="验证所选部件"]:not(:disabled)');
  await inside(view+' .word-source-schema','601%');
  await inside(view+' .word-source-schema','Strict');
  const evidence=await evaluate(ui(view+' .word-source-schema')+'.textContent');
  assert.equal(evidence.includes('fontTable.xml'),false);
  await shot('checklist-docx-102-part-attribute-schema-diagnostic');
  await closeTool();
  await toggleMax(false);
  passed('DOCX-V002');
}
