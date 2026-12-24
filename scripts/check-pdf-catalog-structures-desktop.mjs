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

const parts = 'pdf-45-harbor-variable-print-parts.pdf';
const attachments = 'pdf-44-harbor-multiscope-associated-files.pdf';
const replacement = 'comparison-44-cargo-manifest.csv';
const tagged = 'pdf-46-harbor-tagged-catalog.pdf';
export const pdfCatalogStructuresFixtures = [parts, attachments, replacement, tagged];
export const pdfCip4ContactsFixtures = ['arlington-cip4-contact-roles/pdf20-harbour-cip4-contact-roles.pdf'];

const canvas = page => '.pdf-stage[data-page="' + page + '"]:not([hidden]) canvas.pdf-page';
const editMode = 'button.document-mode[aria-label="编辑"]';
const ribbon = '.document-ribbon:not([hidden]) ';
const modal = '.pdf-catalog-details[open]';
const button = caption => 'button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';

export async function checkPdfCip4ContactsDesktop({openOffice,saveDocument,reopenSavedOffice,evaluate,ui,hit,resize,until,
  shot,passed,activeDocument,host}) {
  const source=pdfCip4ContactsFixtures[0].split('/').at(-1);
  const details=ribbon+button('格式声明与输出意图');
  const inspect=async label=>{
    await hit('enter native editing for the print job',editMode);
    await hit('open the editing ribbon',ribbon+'[role=tab][aria-label="编辑"]');
    await hit('open the print metadata inspector',details);
    const row=await until(()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(modal+' [data-pdf-part-id]')}))
      .find(row=>row.textContent.includes('CIP4_Accounting'))?.textContent`),'render the authored contact roles in the app');
    for (const term of ['CIP4_Accounting','CIP4_Administrator','CIP4_Sender','Invoices for the press job','Production approval contact',
      'Dispatch origin contact','Quill','Pearl','Reef','CIP4_NamePrefix','CIP4_NameSuffix']) assert.ok(row.includes(term),term);
    await shot(label);
    await hit('close the print metadata inspector',modal+' '+button('关闭'));
  };
  await resize(1500,950);
  await openOffice(source,canvas(1));
  await inspect('pdf-cip4-contact-roles');
  const id=await activeDocument();
  const {content}=await host.runtime.dispatch('document.preview',{id,page:1});
  const parts=content.documentParts.nodes.filter(node=>typeof node.pageStart==='number');
  await host.runtime.dispatch('document.command',{id,command:{kind:'pdf.setDocumentPartRanges',ranges:[
    {id:parts[0].id,start:1,end:2},{id:parts[1].id,start:3,end:3},
  ]}});
  await saveDocument();
  await reopenSavedOffice(source,canvas(1));
  const opened=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
  assert.equal(opened.content.documentParts.pageLinks[1].partRef,parts[0].ref);
  await inspect('pdf-cip4-contact-roles-reopened');
  assert.equal(await evaluate(`Boolean(${ui(canvas(1))})`),true);
  passed('PDF CIP4 production contact roles and native document part ranges after save and reopen');
}

export async function checkPdfCatalogStructuresDesktop({ openOffice, saveDocument, reopenSavedOffice, evaluate,
  valueOf, ui, hit, resize, shot, until, passed, toggleMax, project, savedChecklistSamples, waitForForm, activeDocument, host }) {
  const snapshot = async () => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(), page:1 })).content;
  const canvasPixel = (page, x, y) => evaluate(`(() => {
    const node = ${ui(canvas(page))};
    if (!node?.width || !node.height) return null;
    return Array.from(node.getContext('2d').getImageData(Math.round(node.width * ${x}), Math.round(node.height * ${y}), 1, 1).data);
  })()`);
  const painted = (page, x, y, predicate) => until(async () => {
    const pixel = await canvasPixel(page, x, y);
    return pixel?.[3] === 255 && predicate(pixel) ? pixel : false;
  }, 'paint authored content at page ' + page);
  const blue = ([r, g, b]) => b > g && g > r;
  const edit = () => hit('open PDF editing ribbon', editMode);
  const tab = caption => hit('open tab ' + caption, ribbon + '[role=tab][aria-label=' + JSON.stringify(caption) + ']');
  const command = caption => hit('use structure control ' + caption, ribbon + button(caption));
  const menu = caption => hit('choose attachment ' + caption, '[role=menuitem][aria-label=' + JSON.stringify(caption) + ']');
  const set = (caption, value, tag = 'input') => valueOf('.form-popover ' + tag + '[aria-label=' + JSON.stringify(caption) + ']', value);
  const submit = async () => {
    await hit('commit native structure edit', '.form-popover button[type=submit]');
    await waitForForm();
  };
  const inspect = async terms => {
    await command('格式声明与输出意图');
    await until(() => evaluate(`(() => {
      const node = ${ui(modal)};
      return !!node && ${JSON.stringify(terms)}.every(value => node.textContent.includes(value));
    })()`), 'document details display ' + terms.join(' · '));
    await hit('close document details', modal + ' ' + button('关闭'));
  };
  const recordSaved = name => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples,{ recursive: true });
    copyFileSync(join(project, name),join(savedChecklistSamples,name.replace('.pdf','-desktop-native-reopened.pdf')));
  };

  await resize(1500,950);
  await openOffice(parts,canvas(1));
  const first = await painted(1,.16,.43,blue);
  await edit();
  await tab('编辑');
  await inspect(['PDF/VT-3','文档部分','Harbor mailing','North Pier','South Pier']);
  await command('文档部分页范围');
  await set('结束页 · North Pier','2');
  await set('起始页 · South Pier','3');
  await submit();
  await until(async () => (await snapshot()).documentParts.nodes[1].pageEnd === 2, 'native document part mutation');
  await saveDocument();
  await reopenSavedOffice(parts,canvas(1));
  const reopened = (await snapshot()).documentParts;
  assert.deepEqual(reopened.nodes.map(value => [value.pageStart,value.pageEnd]),[[undefined,undefined],[1,2],[3,3]]);
  assert.equal(reopened.nodes[1].metadata.Batch,'North Pier');
  assert.deepEqual(await painted(1,.16,.43,blue),first);
  await shot('checklist-pdf-45-document-parts-native-reopened');
  recordSaved(parts);
  await toggleMax(false);

  await openOffice(attachments,canvas(1));
  const attachmentPage = await painted(1,.16,.43,blue);
  const nativeManifest = (await snapshot()).attachments.find(item => item.filename === 'manifest.csv');
  assert.equal(nativeManifest.association,'Data');
  assert.deepEqual(nativeManifest.associations.map(claim => claim.scope).sort(),['document','object','object','page']);
  await edit();
  await tab('编辑');
  await inspect(['关联文件','manifest.csv','Data','文档','页 1','FileAttachment','Form','Supplement','Source']);
  await tab('工具');
  await command('附件关系');
  await menu('manifest.csv');
  await set('关系','Alternative','select');
  await submit();
  await command('替换附件内容');
  await menu('manifest.csv');
  const picker = '.path-picker[open]';
  const row = picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project,replacement)) + ']';
  await until(() => evaluate(`Boolean(${ui(row)})`), 'file selector lists the alternate cargo manifest in the fixture directory');
  await hit('select replacement attachment contents',row);
  await hit('confirm replacement attachment contents',picker + ' ' + button('确认'));
  await until(() => evaluate('!' + ui(picker)), 'standalone attachment picker closes');
  const attachmentBytes = async () => {
    // Resource handles are issued per document revision. Locate the same
    // Filespec after each edit and again after closing and reopening.
    const current = (await snapshot()).attachments.find(item => item.id === nativeManifest.id);
    assert.equal(current.filename,nativeManifest.filename);
    const response = await host.runtime.dispatch('document.resource',{ id:await activeDocument(), resource:current.resourceId });
    return Buffer.from(response.base64,'base64').toString();
  };
  const manifestBytes = 'item,weight\ncrane,31\n';
  await until(async () => await attachmentBytes() === manifestBytes, 'read newly embedded native attachment bytes');
  await saveDocument();
  await reopenSavedOffice(attachments,canvas(1));
  const saved = (await snapshot()).attachments.find(item => item.filename === 'manifest.csv');
  assert.equal(saved.association,'Alternative');
  assert.deepEqual(saved.associations,nativeManifest.associations);
  assert.equal(await attachmentBytes(),manifestBytes);
  assert.deepEqual(await painted(1,.16,.43,blue),attachmentPage);
  await shot('checklist-pdf-44-associated-files-native-reopened');
  recordSaved(attachments);
  await toggleMax(false);
  passed(...['P105','P106','P107','P109','P111','P112','P114','E137','E247','E248'].map(id => 'PDF-' + id));

  await openOffice(tagged,canvas(1));
  const taggedPage = await painted(1,.16,.43,blue);
  const before = await snapshot();
  assert.deepEqual(before.pages[0].markedContent.find(item => item.mcid === 1).elementIds,['struct:24:0']);
  await edit();
  await tab('编辑');
  await inspect(['PDF/UA-2', '目录资源', '名称树', '数字树', 'PageLabels', 'ParentTree', 'Survey route',
    'HarborArchive', 'berth-attachments.csv', '可访问结构', 'http://iso.org/pdf2/ssn', 'Heading → H1',
    'Blue rectangle representing the north berth']);
  await command('编辑结构标签');
  await menu('Figure · Blue rectangle representing the north berth · #24:0');
  await set('角色','Formula');
  await set('替代文字','蓝色泊位示意图 · Berth schematic','textarea');
  await submit();
  await until(async () => (await snapshot()).logicalStructure.elements.find(item => item.id === 'struct:24:0').type === 'Formula',
    'change the native logical structure role');
  await command('结构阅读顺序');
  await menu('Document · #22:0');
  await set('Formula · 蓝色泊位示意图 · Berth schematic · #24:0','3');
  await set('CustomPara · #25:0','2');
  await submit();
  await until(async () => (await snapshot()).logicalStructure.elements.find(item => item.id === 'struct:22:0').kids[1].ref === '25:0',
    'change sibling reading order in the native structure tree');
  await saveDocument();
  await reopenSavedOffice(tagged,canvas(1));
  const taggedAfter = await snapshot();
  const tree = taggedAfter.logicalStructure;
  const figure = tree.elements.find(item => item.id === 'struct:24:0');
  assert.equal(figure.type,'Formula');
  assert.equal(figure.alternateDescription,'蓝色泊位示意图 · Berth schematic');
  assert.deepEqual(tree.elements.find(item => item.id === 'struct:22:0').kids.map(item => item.ref),['23:0','25:0','24:0','28:0']);
  assert.deepEqual(tree.parentTree,before.logicalStructure.parentTree);
  assert.deepEqual(taggedAfter.catalogResources,before.catalogResources);
  assert.deepEqual(await painted(1,.16,.43,blue),taggedPage);
  await shot('checklist-pdf-46-tagged-catalog-native-reopened');
  recordSaved(tagged);
  await toggleMax(false);
  passed(...['P091','P092','P100','P101','P110','P116','P117','P119','P121','P122','P123','P124','P125','P126','P317',
    'E250','E251','E252'].map(id => 'PDF-' + id));
}
