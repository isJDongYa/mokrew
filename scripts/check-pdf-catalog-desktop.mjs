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
import { copyFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';

const file = 'pdf-43-harbor-xmp-and-output-intents.pdf';
const engineering = 'comparison-43-engineering-identifiers.pdf';
const external = 'comparison-43-external-press-identifiers.pdf';
const raster = 'comparison-43-pdf-raster1-declaration.pdf';
export const pdfCatalogFixtures = [file, engineering, external, raster];
const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
const pdfEdit = 'button.document-mode[aria-label="编辑"]';
const tools = '.document-ribbon:not([hidden]) ';
const modal = '.pdf-catalog-details[open]';
const profile = tools + 'button[aria-label="格式声明与输出意图"]';
const form = '.form-popover';
const passIds = ['P103','P104','P108','P127','P128','P129','P130','P131','P132','P315','P316','P318','E138','E139'];

export async function checkPdfCatalogDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, valueOf, ui, hit, resize, shot, until,
    passed, toggleMax, project, savedChecklistSamples, waitForForm, activeDocument, host } = context;
  const snapshot = async () => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(), page:1 })).content;
  const picture = async (x, y) => evaluate(`(() => {
    const node = ${ui(canvas)};
    if (!node?.width || !node.height) return null;
    const value = node.getContext('2d').getImageData(Math.round(node.width * ${x}), Math.round(node.height * ${y}), 1, 1).data;
    return Array.from(value);
  })()`);
  const colored = (x, y, color = 'blue') => until(async () => {
    const rgba = await picture(x,y);
    return rgba?.[3] === 255 && (color === 'blue' ? rgba[2] > rgba[1] && rgba[1] > rgba[0] : rgba[0] > rgba[1] && rgba[1] > rgba[2]) ? rgba : null;
  }, 'paint the actual PDF color witness');
  const edit = async () => {
    const status=()=>host.runtime.dispatch('document.status',{id:activeId});
    const activeId=await activeDocument();
    if((await status()).mode!=='edit') {
      await hit('enter native PDF editing',pdfEdit).catch(async error=>{
        await shot('pdf-43-mode-unavailable');
        const current=await status();
        console.error(JSON.stringify({name:current.name,mode:current.mode,
          buttons:await evaluate('Array.from(document.querySelectorAll("button.document-mode"),n=>n.outerHTML.slice(0,200))')}));
        throw error;
      });
      await until(async()=>(await status()).mode==='edit','confirm the active document owns the editing session');
    }
    await hit('show the editable document metadata tools',tools + '[role=tab][aria-label="编辑"]');
  };
  const editCommand = label => hit('open '+label, tools + 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const set = (label, value, tag = 'input') => valueOf(form + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']', value);
  const submit = async () => {
    await hit('commit native metadata draft', form + ' button[type=submit]');
    await waitForForm();
  };
  const see = (selector, terms) => until(() => evaluate(`(() => {
    const node = ${ui(selector)};
    return !!node && ${JSON.stringify(terms)}.every(value => node.textContent.includes(value));
  })()`), 'show ' + terms.join(' · '));
  const profiles = filename => snapshot().then(state => state.profileDeclarations.map(value => value.label));
  const showProfile = async labels => {
    await hit('inspect visible document format and output intent data', profile);
    await see(modal, labels);
    await shot('checklist-pdf-43-' + labels[0].replace(/[^a-zA-Z0-9]+/g, '-'));
    await hit('close the profile panel',modal + ' button[aria-label="关闭"]');
  };
  await resize(1500,950);
  await openOffice(file, canvas);
  const before = await colored(.16,.43);
  await see('.pdf-stage[data-page="1"] .pdf-text', ['Harbor metadata witness']);
  await edit();
  await showProfile(['PDF/A-4f', 'PDF/UA-2', 'Harbor display', 'Dockside page profile', 'Dockside object metadata']);
  const synced='联运文档 & Harbor';
  const expectTitle=async(changed,description)=>until(async()=>{
    const {documentInfo,documentMetadata,objectMetadata}=await snapshot();
    return documentInfo.Title===(changed?synced:'Formally distinct document info') &&
      documentMetadata.title===(changed?synced:'Harbor XMP index') && documentInfo.Author==='Harbor registry' &&
      documentMetadata.author==='North Pier team' && objectMetadata[0].title==='Harbor XMP index';
  },description);
  await expectTitle(false,'preserve the distinct source Info and XMP values');
  await editCommand('文档属性');
  await until(()=>evaluate(`${ui(form+' select[aria-label="写入位置"]')}?.value==='both'`),'offer synchronization for an existing XMP packet');
  await set('标题',synced);
  await shot('pdf-43-metadata-target');
  await submit();
  await expectTitle(true,'apply a single title change to both stores without overwriting distinct authors');
  await hit('undo the title change','.office-quick-actions button[aria-label="撤销"]:enabled');
  await expectTitle(false,'restore the previous two titles in one history step');
  await hit('redo the title change','.office-quick-actions button[aria-label="重做"]:enabled');
  await expectTitle(true,'redo the title synchronization');
  await saveDocument();
  await reopenSavedOffice(file,canvas);
  await expectTitle(true,'reopen the saved synchronized title');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-43-synchronized.pdf'));
  }
  await edit();
  await editCommand('XMP 属性');
  await until(() => evaluate(`${ui(form + ' input[aria-label="标题"]')}?.value === ${JSON.stringify(synced)}`), 'read XMP title from alternate XML prefixes');
  await set('标题', '桌面核对 & Harbor');
  await set('作者', '港口登记簿');
  await set('说明', 'Native Catalog edit', 'textarea');
  await set('关键词', 'catalog and profile');
  await submit();
  await editCommand('文档语言');
  await until(() => evaluate(`${ui(form + ' input[aria-label="语言标记"]')}?.value === "en-GB"`), 'read the original Catalog language');
  await set('语言标记', 'zh-Hans-CN');
  await submit();
  await until(async () => {
    const state = await snapshot();
    return state.documentLanguage === 'zh-Hans-CN' && state.documentMetadata.title === '桌面核对 & Harbor';
  }, 'read the live native metadata from the current revision');
  await saveDocument();
  await reopenSavedOffice(file, canvas);
  const after = await snapshot();
  assert.equal(after.documentInfo.Title,synced);
  assert.equal(after.documentLanguage, 'zh-Hans-CN');
  assert.equal(after.documentMetadata.title, '桌面核对 & Harbor');
  assert.equal(after.documentMetadata.author, '港口登记簿');
  assert.equal(after.documentMetadata.description, 'Native Catalog edit');
  assert.equal(after.documentMetadata.keywords, 'catalog and profile');
  assert.equal(after.objectMetadata[0].title, 'Harbor XMP index');
  assert.deepEqual(await colored(.16,.43), before);
  await shot('checklist-pdf-43-native-catalog-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(join(project,file),join(savedChecklistSamples, 'pdf-43-desktop-native-catalog-reopened.pdf'));
  }
  await toggleMax(false);

  await openOffice(engineering, canvas);
  assert.ok((await profiles(engineering)).includes('PDF/A-4e'));
  await colored(.16,.43);
  await edit();
  await showProfile(['PDF/A-4e', 'PDF/E-1']);
  await toggleMax(false);

  await openOffice(external, canvas);
  await colored(.16,.43);
  await edit();
  await showProfile(['PDF/X-4p', 'PDF/VT-2', 'External press RGB']);
  await toggleMax(false);

  await openOffice(raster, canvas);
  await colored(.25,.50);
  await colored(.75,.50,'orange');
  await edit();
  await showProfile(['PDF/R-1']);
  await toggleMax(false);
  passed(...passIds.map(id=>'PDF-'+id));
}
