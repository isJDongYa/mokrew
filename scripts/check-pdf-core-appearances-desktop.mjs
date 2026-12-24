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
import {existsSync,copyFileSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {tool,owner,page,stage} from './check-pdf-core-metrics-desktop.mjs';

const fixture='pdf-core-mokrew-k156-appearance-states-20261214-29d1.pdf';
export const pdfCoreAppearanceFixtures=[fixture];
export async function checkPdfCoreAppearancesDesktop(ctx) {
  const {resize,openOffice,activeDocument,hit,until,ui,evaluate,call,project,saveDocument,
    reopenSavedOffice,shot,mouseClick,savedChecklistSamples}=ctx;
  const source=join(project,fixture),initial=readFileSync(source);
  const output=savedChecklistSamples??project;
  const original=join(output,'original-states.pdf');
  writeFileSync(original,initial);
  await resize(1640,990);
  await owner(ctx);
  await openOffice(fixture,page(1));
  const fields=async()=>Object.fromEntries((await tool(ctx,'document_read',{
    id:await activeDocument(),pdf:{scope:'fields'}})).content.items.map(f=>[f.name,f]));
  const field=name=>stage(1)+' .pdf-page-widget [aria-label="'+name+'"]';
  const mounted=async(name,value)=>evaluate(`(()=>{
    const control=${ui(field(name))};
    if(!control||!control.getClientRects().length||control.disabled) return false;
    return (control.type==='checkbox'?(control.checked?'Yes':'Off'):control.value)===${JSON.stringify(value)};
  })()`);
  const wait=(name,value)=>until(async()=>(await fields())[name].value===value && await mounted(name,value),
    name+' commits and paints '+value);
  const history=async(name,before,after)=>{
    await wait(name,after);
    for(const [label,value] of [['撤销',before],['重做',after]]) {
      await hit(label+' '+name,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
      await wait(name,value);
    }
  };
  await hit('enter editor','button.document-mode[aria-label="编辑"]');
  await hit('show form tools','.document-ribbon [role=tab][aria-label="填写并签名"]');
  await hit('activate fields','.document-ribbon button[aria-label="填写字段"]:enabled');
  for(const [name,text] of [['Dispatch','Route 7\nBay 2'],['Count','OK']]) {
    await wait(name,name);
    await mouseClick(field(name));
    await until(()=>evaluate('document.activeElement==='+ui(field(name))),'focus '+name);
    await evaluate(ui(field(name))+'.select()');
    await call('Input.insertText',{text});
    assert.equal(await evaluate(ui(field(name))+'.value'),text);
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9});
    await history(name,name,text);
  }
  await wait('Done','Off');
  await mouseClick(field('Done'));
  await history('Done','Off','Yes');
  assert.deepEqual(readFileSync(source),initial);
  await saveDocument();
  await reopenSavedOffice(fixture,page(1));
  const current=await fields();
  assert.deepEqual([current.Dispatch.value,current.Count.value,current.Seal.value,current.Done.value],
    ['Route 7\nBay 2','OK','Seal','Yes']);
  copyFileSync(source,join(output,'saved-states.pdf'));
  const downloads=join(project,'forms-print');
  mkdirSync(downloads);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  await hit('open normal print state','.document-reading-controls:not([hidden]) button[aria-label="打印预览"]');
  const preview='dialog.pdf-print-preview[open]';
  const button=preview+' .panel-toolbar button[aria-label="导出打印版 PDF"]:enabled';
  await until(()=>evaluate('Boolean('+ui(button)+') && Boolean('+ui(preview+' [data-pdf-print-page="1"] img')+'?.naturalWidth)'),'render the printable page');
  await shot('print-normal-form-appearance');
  await hit('export actual print PDF',button);
  const file=join(downloads,fixture.replace('.pdf','-print.pdf'));
  await until(()=>existsSync(file)&&readFileSync(file).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),'write the print file');
  const printed=join(output,'printed.pdf');
  copyFileSync(file,printed);
  const proof=execFileSync('python3',['scripts/check-pdf-core-appearances.py',original,source,output,printed],{encoding:'utf8'});
  writeFileSync(join(output,'states.json'),proof);
  console.log('PDF-K-156 verified each saved appearance in a widget-free PDF and normal state on an actual print export');
}
