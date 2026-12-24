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
import {copyFileSync,existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {attachmentName,externalLink,externalTip,internalLink,internalTip,linkAttachmentFixture,
  testLinkAttachmentPackage} from './check-xlsx-worksheet-attachments.mjs';

export const worksheetAttachmentFixtures=[linkAttachmentFixture,attachmentName];

export async function checkXlsxWorksheetAttachments({openOffice,reopenSavedOffice,saveDocument,evaluate,ui,until,shot,hit,
  resize,toggleMax,valueOf,waitForForm,pressEnter,project,savedChecklistSamples,gridValue,call,passed,mousePoint,mouseClick,
  activeDocument,host}) {
  const native=join(project,linkAttachmentFixture);
  const original=readFileSync(native), payload=readFileSync(join(project,attachmentName));
  const grid='.worksheet-grid:not([hidden])';
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const marker=(ref,kind)=>cell(ref)+' button[data-hyperlink-kind='+JSON.stringify(kind)+']';
  const attachment='.worksheet-drawing[data-drawing-kind="attachment"][data-drawing-name='+JSON.stringify(attachmentName)+']';
  const ribbon='.document-ribbon:not([hidden])';
  const button=label=>ribbon+' button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const tab=label=>ribbon+' [role=tab][aria-label='+JSON.stringify(label)+']';
  const form=label=>'.form-popover [aria-label='+JSON.stringify(label)+']';
  const submit='.form-popover button[type=submit]';
  const nameBox='.worksheet-formula-editing input:first-child';
  const ready=(selector,detail)=>until(()=>evaluate('Boolean('+ui(selector)+')'),detail);
  const revisedTip='Open the calibrated operator result';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const sheetContent=async()=>{
    const id=await activeDocument();
    const {workbook}=(await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content;
    const {rows}=(await host.runtime.dispatch('document.preview',{id,view:'grid',sheet:workbook.sheets[0].id,
      rowStart:1,rowCount:4,columnStart:1,columnCount:2})).content;
    return rows.flatMap(row=>row.cells).map(({ref,value,rawValue,formula,textKind,styleId})=>({ref,value,rawValue,formula,textKind,styleId}));
  };

  async function select(ref){
    await pressEnter(nameBox,ref);
    await ready(cell(ref)+'.worksheet-active-cell','select '+ref);
  }
  async function link(ref,kind,destination,tip){
    await select(ref);
    await hit('open Insert tools',tab('插入'));
    await hit('create a '+kind+' cell hyperlink',button('链接'));
    await ready(submit,'show hyperlink inputs');
    await valueOf(form('链接类型'),kind);
    await valueOf(form('链接目标'),destination);
    await valueOf(form('提示文字'),tip);
    await hit('save the native hyperlink form',submit);
    await waitForForm();
    await ready(marker(ref,kind),'paint native '+kind+' link');
  }
  const showTip=tip=>until(()=>evaluate(ui(marker('A2','internal'))+'?.title.startsWith('+JSON.stringify(tip+'\n')+')'),
    'show the native link screen tip '+tip);
  async function editLink(){
    const scope=await sheetContent(),before=await status();
    await mouseClick(cell('A2')+' .worksheet-cell-content');
    await ready(cell('A2')+'.worksheet-active-cell','clicking hyperlink text selects its cell without navigating');
    const at=await mousePoint(marker('A2','internal'));
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
    await showTip(internalTip);
    const right=(type,buttons)=>call('Input.dispatchMouseEvent',{type,...at,button:'right',buttons,clickCount:1});
    await right('mousePressed',2);
    await right('mouseReleased',0);
    await ready('[role=menuitem][aria-label="打开链接"]','native hyperlink menu offers navigation separately');
    await mouseClick('[role=menuitem][aria-label="编辑链接"]:not(:disabled)');
    await ready(submit,'open the existing hyperlink form');
    const fields=['链接类型','链接目标','提示文字'].map(label=>ui(form(label))+'.value');
    assert.deepEqual(await evaluate('['+fields.join(',')+']'),['internal',internalLink,internalTip]);
    assert.equal((await status()).revision,before.revision);
    await valueOf(form('提示文字'),revisedTip);
    await mouseClick(submit);
    await waitForForm();
    await showTip(revisedTip);
    assert.equal((await status()).cursor,before.cursor+1);
    assert.deepEqual(await sheetContent(),scope);
    await hit('undo only the link property','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
    await showTip(internalTip);
    await hit('redo only the link property','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
    await showTip(revisedTip);
    await shot('xlsx-visual-094-hyperlink-context-edit');
    return scope;
  }
  async function inspectLinks(){
    for(const [address,kind,target,tip] of [['A2','internal',internalLink,revisedTip],['A3','external',externalLink,externalTip]]){
      const node=ui(marker(address,kind));
      await until(()=>evaluate(node+'?.dataset.hyperlinkTarget==='+JSON.stringify(target)),'paint '+address+' URI');
      assert.ok(String(await evaluate(node+'.title')).includes(tip));
    }
    await hit('follow the saved in-workbook hyperlink',marker('A2','internal'));
    await until(()=>evaluate(ui(cell('D4')+'.worksheet-active-cell')+'?.textContent.trim() === "Return desk 42"'),
      'navigate to the quoted apostrophe worksheet and D4');
    await gridValue('Link board','A1','Survey documents and readings');
  }
  async function selectAsset(){
    const picker='.path-picker[open]';
    const address=picker+' .path-picker-toolbar input';
    const idle=picker+' .path-picker-list[aria-busy="false"]';
    await ready(idle,'let the shared file picker finish loading');
    if(await evaluate(ui(address)+'.value')!==project) {
      await evaluate('(() => { const directory='+ui(address)+'; directory.value='+JSON.stringify(project)+'; directory.form.requestSubmit(); })()');
    }
    const row=idle+' .path-picker-row[data-path='+JSON.stringify(join(project,attachmentName))+']';
    await hit('choose the synthetic Unicode calibration file',row);
    await ready(row+'[aria-selected=true]','select the intended local payload');
    await hit('confirm the local file',picker+' .path-picker-accept:not(:disabled)');
    await until(()=>evaluate('!'+ui(picker)),'commit local file package and close the picker');
  }
  function visibleArt(){
    return until(()=>evaluate(`(() => {
      const picture=${ui(attachment+' img')},anchor=${ui(cell('B7'))};
      if(!picture||!anchor||picture.naturalWidth!==420||picture.naturalHeight!==68)return false;
      const bounds=picture.getBoundingClientRect(), cell=anchor.getBoundingClientRect();
      return bounds.width>220 && bounds.height>25 && Math.abs(bounds.left-cell.left)<2 && Math.abs(bounds.top-cell.top)<2
        && picture.alt===${JSON.stringify(attachmentName)};
    })()`),'paint the real attached filename thumbnail at B7');
  }

  await resize(1700,1040);
  await openOffice(linkAttachmentFixture,grid);
  await hit('enter edit mode','button.document-mode[aria-label="编辑"]');
  await ready(nameBox,'mount native worksheet editing');
  await link('A2','internal',internalLink,internalTip);
  await link('A3','external',externalLink,externalTip);
  const cellsBeforeAttachment=await editLink();
  await inspectLinks();
  await select('B7');
  await hit('open Insert ribbon for local file',tab('插入'));
  await hit('insert an anchored file attachment',button('插入附件'));
  await selectAsset();
  await visibleArt();
  await shot('xlsx-111-links-and-native-package');
  await saveDocument();
  const artwork=testLinkAttachmentPackage(original,readFileSync(native),payload,revisedTip);
  await reopenSavedOffice(linkAttachmentFixture,grid);
  assert.deepEqual(await sheetContent(),cellsBeforeAttachment);
  await inspectLinks();
  await visibleArt();
  const output=join(project,'native-attachment-download');
  mkdirSync(output);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:output});
  try {
    await hit('download the embedded workbook file',attachment+' button.worksheet-attachment-preview');
    const file=join(output,attachmentName);
    await until(()=>existsSync(file) && readFileSync(file).equals(payload),'extract the exact embedded file after reopen');
  } finally {
    await call('Page.setDownloadBehavior',{behavior:'default'});
  }
  await shot('xlsx-111-native-package-reopened');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(native,join(savedChecklistSamples,linkAttachmentFixture));
    writeFileSync(join(savedChecklistSamples,'xlsx-111-embedded-file-icon.png'),artwork);
    copyFileSync(join(output,attachmentName),join(savedChecklistSamples,attachmentName));
  }
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E240','XLSX-E241');
}
