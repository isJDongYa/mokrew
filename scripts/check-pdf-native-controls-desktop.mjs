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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const file = 'pdf-50-canal-native-links-bookmarks-and-text.pdf';
export const pdfNativeControlFixtures = [file];
const paper = page => `.pdf-stage[data-page="${page}"]:not([hidden]) canvas.pdf-page`;
const edit = 'button.document-mode[aria-label="编辑"]';
const read = 'button.document-mode[aria-label="只读"]';
const reader = '.document-reading-controls:not([hidden])';
const command = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';

export async function checkPdfNativeControlsDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, ui, waitForForm, call, mouseClick } = context;
  const path = join(project,file);
  const original = readFileSync(path);
  const state = async (page = 1) => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(), page })).content;
  const insert = (label, value, tag = 'input') => valueOf('.form-popover ' + tag + '[aria-label=' + JSON.stringify(label) + ']',String(value));
  const populate = async (name, fields) => {
    await hit(name, command(name));
    for (const [label, value, tag] of fields) await insert(label, value, tag);
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  };
  const editTab = async () => hit('show native text, links and bookmarks', '.document-ribbon:not([hidden]) [role=tab][aria-label="编辑"]');
  const nativeText = async value => (await state()).pages[0].textItems.find(item => item.text === value);
  const originalLine = 'UPPER RED TIDE LOWER';
  const updatedLine = 'UPPER BLUE TIDE LOWER';
  const finalLine = 'UPPER BLUE LOWER';
  const getRun = value => `[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span[data-office-pdf-text]')].find(node => node.textContent === ${JSON.stringify(value)})`;
  const selectRange = async (source, start, end) => {
    const run = getRun(source);
    await until(() => evaluate('Boolean(' + run + ')'), 'render selectable text span ' + source);
    const geometry = await evaluate(`(() => {
      const node = ${run};
      node.scrollIntoView({block:'center',inline:'nearest'});
      const first = document.createRange(), last = document.createRange();
      first.setStart(node.firstChild,${start}); first.setEnd(node.firstChild,${start}+1);
      last.setStart(node.firstChild,${end}-1); last.setEnd(node.firstChild,${end});
      const a = first.getBoundingClientRect(), b = last.getBoundingClientRect();
      return { x:a.left + .2 * a.width, y:a.top + .5 * a.height, to:b.left + .85*b.width };
    })()`);
    const {x,y,to} = geometry;
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',x,y,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:to,y,button:'left',buttons:1});
    await until(() => evaluate(`window.getSelection()?.toString() === ${JSON.stringify(source.slice(start,end))}`),'select the specified native glyphs');
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:to,y,button:'left',buttons:0,clickCount:1});
  };
  const selectLink = async link => {
    const [left,bottom,right,top] = (await state()).pageSizes[0].cropBox;
    const x = ((link.rect[0]+link.rect[2])/2-left)/(right-left), y = (top-(link.rect[1]+link.rect[3])/2)/(top-bottom);
    await hit('return to the editable first page', '.office-nav [data-office-pdf-page="1"]');
    await until(() => evaluate('Boolean(' + ui(paper(1)) + ')'), 'render the first editable page for link selection');
    await hit('use the native link tool for overlapping content',command('链接编辑模式'));
    await until(()=>evaluate('Boolean('+ui('.pdf-document[data-pdf-tool="link"]')+')'),'switch to editing link targets');
    const anchor = await evaluate(`(() => {
      const rect = ${ui(paper(1))}.getBoundingClientRect();
      return { x:rect.left + rect.width * ${x}, y:rect.top + rect.height * ${y} };
    })()`);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...anchor});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...anchor,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...anchor,button:'left',buttons:0,clickCount:1});
    await until(() => evaluate('Boolean(' + ui(command('编辑选中链接')) + ')'), 'select the native link used to update its target');
  };

  await resize(1490,950);
  await openOffice(file,paper(1));
  await hit('fit first physical page',reader+' button[aria-label="适应整页"]');
  // The source includes an unsupported URI. Preserve its unavailable marker
  // and separately count the actual navigation targets authored below.
  const links=async()=>evaluate(`Array.from(document.querySelectorAll('.pdf-stage[data-page="1"] button[data-pdf-link]'),
    node=>({id:node.dataset.pdfLink,unavailable:node.hasAttribute('data-pdf-link-unavailable'),name:node.getAttribute('aria-label')}))`);
  const blocked={id:'annot:11:0',unavailable:true,name:'链接不可用'};
  assert.deepEqual(await links(),[blocked]);
  assert.ok(await nativeText(originalLine));
  await hit('enter the native PDF editor',edit);
  await editTab();
  await selectRange(originalLine,6,9);
  await hit('edit the selected glyphs',command('编辑选中文字'));
  assert.equal(await evaluate(ui('.form-popover input[aria-label="文字"]')+'.value'),'RED');
  await insert('文字','BLUE');
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  await until(() => nativeText(updatedLine),'replace the native Tj operand within its selected range');
  await selectRange(updatedLine,11,16);
  await hit('delete the exact selected glyph range',command('删除选中文字'));
  await until(() => nativeText(finalLine),'remove the chosen glyphs and leave surrounding text');
  await until(() => evaluate('Boolean(' + getRun(finalLine) + ')'), 'refresh the rendered text and ribbon after deletion');
  // The moved title and target text use independent content streams and xref objects.
  await populate('添加文字',[['文字','Native PDF insertion']]);
  await until(() => nativeText('Native PDF insertion'),'show the native insertion in the projected PDF');
  await populate('添加书签',[['标题','Canal handoff'],['目标页码',1]]);
  const firstId = (await state()).outline[0].id;
  await populate('添加书签',[['标题','Engineering grid'],['目标页码',2]]);
  const secondId = (await state()).outline.find(item => item.title === 'Engineering grid').id;
  await populate('移动书签层级',[['书签',secondId,'select'],['新上级书签',firstId,'select']]);
  await until(async () => (await state()).outline[0].items[0]?.id === secondId,'attach the native bookmark below the chosen parent');
  await populate('更改书签目标',[['书签',secondId,'select'],['新目标页码',3]]);
  await until(async () => (await state()).outline[0].items[0]?.pageNumber === 3,'target the third physical page');
  await populate('链接',[['链接类型','page','select'],['目标页码',2]]);
  const authored = await until(async () => (await state()).pages[0].annotations.find(item => item.destination?.pageNumber === 2),'create the native internal link annotation');
  await hit('test the authored reader link',read);
  await hit('go to source link destination','.pdf-stage[data-page="1"] [role=link][aria-label="跳到 PDF 第 2"]');
  await until(() => evaluate(ui('.pdf-page-status')+'?.textContent === "2 / 3 · SHEET-8"'),'follow the created link to the second page');
  await hit('retarget the link in edit mode',edit);
  await editTab();
  await selectLink(authored);
  await populate('编辑选中链接',[['链接类型','page','select'],['目标页码',3]]);
  await until(async () => (await state()).pages[0].annotations.find(item => item.id === authored.id)?.destination?.pageNumber === 3,'update the same native link');

  await saveDocument();
  const saved = readFileSync(path);
  assert.deepEqual(saved.subarray(0,original.length),original);
  await reopenSavedOffice(file,'canvas.pdf-page');
  await valueOf(reader+' input[type=number]', '1');
  await until(() => evaluate(ui('.pdf-stage[data-page="1"] .pdf-text')+'?.textContent.includes("UPPER BLUE LOWER")'),'render the native modified text after saved reopen');
  assert.ok(await nativeText('Native PDF insertion'));
  assert.ok(await nativeText(finalLine));
  assert.equal((await state()).outline[0].items[0].id,secondId);
  assert.equal((await state()).outline[0].items[0].pageNumber,3);
  assert.ok((await state()).pages[0].annotations.some(item => item.id === authored.id));
  assert.deepEqual((await links()).sort((a,b)=>a.id.localeCompare(b.id)),
    [blocked,{id:authored.id,unavailable:false,name:'跳到 PDF 第 3'}].sort((a,b)=>a.id.localeCompare(b.id)));
  await shot('checklist-pdf-50-native-controls-reopened');
  await mouseClick('.pdf-stage[data-page="1"] [role=link][aria-label="跳到 PDF 第 3"]');
  await until(() => evaluate(ui('.pdf-page-status')+'?.textContent === "3 / 3 · SHEET-9"'),'follow the persisted link to the new physical destination');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'pdf-50-native-controls-desktop-reopened.pdf'));
  }
  passed('PDF-E047','PDF-E048','PDF-E049','PDF-E050','PDF-E052','PDF-E099','PDF-E100','PDF-E131','PDF-E132','PDF-E133');
}
