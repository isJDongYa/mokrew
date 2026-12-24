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
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { aLetter, mailMergeFixtures } from './docx-mail-merge-cases.mjs';

export { mailMergeFixtures };

export async function checkDocxMailMerge(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, toggleMax,
    resize, project, savedChecklistSamples, call, ui, waitForForm } = context;
  const [file, protectedSample, source] = mailMergeFixtures;
  const q = JSON.stringify;
  const body = '.document-body';
  const paper = '.office-page';
  const activePaper = body + ' ' + paper;
  const ribbon = '.document-ribbon:not([hidden])';
  const control = name => ribbon + ' button[aria-label=' + q(name) + ']';
  const enabled = name => control(name) + ':not(:disabled)';
  const mailings = '[role=tab][aria-label="邮件合并"]';
  const rows = '.word-merge-recipient-panel [data-word-merge-recipient]';
  const form = '.form-popover form';
  const ready = (selector, label) => until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
  const waitFrame = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  const chooseMailings = async () => {
    if (!await evaluate('Boolean(' + ui(ribbon) + ')')) await hit('Edit the native DOCX', 'button.document-mode[aria-label="编辑"]');
    await ready(ribbon, 'Word editing ribbon');
    await hit('Open command tab','[data-office-tab="reference"]');
    await clickWordRibbon(context,'button[aria-label="打开邮件合并"]');
  };
  const submit = async (name, values) => {
    await hit('Open ' + name, enabled(name));
    await ready(form, 'Form for ' + name);
    await evaluate(`(() => {
      const form = ${ui(form)};
      for (const [label, value] of Object.entries(${q(values)})) {
        const field = form.querySelector('[aria-label=' + JSON.stringify(label) + ']');
        if (!field) throw new Error('Missing Mailings field ' + label);
        field.value = value;
        if (field.value !== value) throw new Error('Mailings field did not accept ' + value);
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
    await waitFrame();
  };
  const closeMenu = async () => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    await until(() => evaluate('!' + ui('.word-merge-recipient-panel')), 'Mailing popup closes');
  };
  const assertParagraphs = async (entries, selector = activePaper, description = 'merged Word paragraphs are painted') => {
    await until(() => evaluate(`(() => {
      const norm = value => value.replace(/\\s+/gu, ' ').trim();
      const visible = [...document.querySelectorAll(${q(selector + ' p[data-paragraph]')})]
        .filter(node => node.getBoundingClientRect().height > 0).map(node => norm(node.innerText));
      return ${q(Object.entries(entries).map(([name, value]) => name + (value ? ': ' + value : '')))}
        .every(expected => visible.includes(norm(expected)));
    })()`), description);
  };
  const persist = (name, data) => {
    writeFileSync(join(project, name), data);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      writeFileSync(join(savedChecklistSamples, name), data);
    }
  };
  const downloaded = destination => until(() => evaluate(`window.__mergeDownloads.find(file => file.name.endsWith(${q(destination)}))`),
    'Receive generated ' + destination + ' bytes from the app download');

  await resize(1840, 1050);
  await openOffice(protectedSample, paper);
  await chooseMailings();
  await ready(control('选择收件人数据源') + ':disabled', 'Readonly Word protection disables mail source changes');
  await toggleMax(false);

  await openOffice(file, paper);
  await chooseMailings();
  await until(() => evaluate(`${ui('.word-merge-source-notice')}?.textContent === 'Operational-Recipients.csv'`
    + ' && Boolean(' + ui(control('收件人表') + ':disabled') + ')'), 'Native external source is named but remains unconnected');
  await hit('Select recipient source', enabled('选择收件人数据源'));
  const picker = '.path-picker[open]';
  const address = picker + ' .path-picker-toolbar input';
  await ready(address, 'Open real recipient file picker');
  await evaluate(`(() => { const address = ${ui(address)}; address.value = ${q(project)}; address.form.requestSubmit(); })()`);
  await ready(picker+' .path-picker-list[aria-busy="false"]','Local directory has finished loading');
  const csvRow=picker+' .path-picker-row[data-path='+q(join(project,source))+']';
  await hit('Choose real CSV source',csvRow);
  await ready(csvRow+'[aria-selected=true]','Selected the intended local CSV');
  await hit('Import recipient file', picker + ' .path-picker-accept:enabled');
  await until(() => evaluate('!' + ui(picker) + ' && Boolean(' + ui(enabled('收件人表')) + ')'), 'CSV imported into native Word draft');

  await hit('Inspect imported recipients', enabled('收件人表'));
  await until(() => evaluate(`(() => {
    const names = [...document.querySelectorAll(${q(rows)})].map(row => row.cells[2].textContent);
    return JSON.stringify(names) === '["Asha Lane","Bo Chen","Cleo Ford","Denu Ali"]'
      && document.querySelector('.word-merge-recipients thead tr').cells.length === 15;
  })()`), 'The rendered recipient table contains all source rows and columns');
  await until(() => evaluate('(() => { const popup = document.querySelector(".word-merge-recipient-panel");'
    + ' const style = popup && getComputedStyle(popup); return style?.visibility === "visible" && Number(style.opacity) > .98; })()'),
    'The recipient table popup is fully visible');
  await shot('docx-65-recipient-table');
  await closeMenu();
  await submit('匹配域', { 名字: 'Given', 姓氏: 'Family' });

  await until(() => evaluate(`(() => {
    const p = [...document.querySelectorAll(${q(activePaper + ' p[data-paragraph]')})].find(node => node.textContent.startsWith('Additional rule:'));
    if (!p) return false;
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last;
    for (let node = walker.nextNode(); node; node = walker.nextNode()) last = node;
    if (!last) return false;
    const start = document.createRange(); start.setStart(last, last.length); start.collapse(true);
    const selection = getSelection(); selection.removeAllRanges(); selection.addRange(start);
    p.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
    return p.classList.contains('office-active-object');
  })()`), 'Select the native Word caret for Next Record');
  await waitFrame();
  let template = await context.activeDocument();
  const inspect = async () => (await context.host.runtime.dispatch('document.preview',{id:template})).content.word;
  // Exercise each local field at the same caret without changing the
  // expected NEXT template used by the subsequent merge assertions.
  for(const [label,code] of [['插入合并域','MERGEFIELD "Given"'],['地址块','ADDRESSBLOCK'],['问候语','GREETINGLINE']]){
    const count=async()=>(await inspect()).fields.filter(f=>f.instruction.trim()===code).length;
    const before=await count();
    if(label==='插入合并域')await submit(label,{'合并列':'Given'});
    else await clickWordRibbon(context,'button[aria-label='+q(label)+']:enabled');
    await until(async()=>await count()===before+1,code+' inserted');await waitFrame();
    await shot('t315-'+code.split(' ')[0]);
    for(const [action,expected] of [['撤销',before],['重做',before+1],['撤销',before]]){
      await hit(action+' '+code,'.office-quick-actions button[aria-label="'+action+'"]:enabled');
      await until(async()=>await count()===expected,action+' '+code);await waitFrame();
    }
  }
  const fieldCount = async () => (await inspect()).fields.filter(f=>f.instruction.trim()==='NEXT').length;
  const previous = await fieldCount();
  await hit('Insert Next Record field', enabled('下一条记录域'));
  await until(async()=>await fieldCount()===previous+1,'new NEXT field');
  await waitFrame();
  await hit('Undo field insertion', '.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>await fieldCount()===previous,'NEXT undone');
  await waitFrame();
  await hit('Redo field insertion', '.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>await fieldCount()===previous+1,'NEXT redone');
  await saveDocument();
  const savedBytes = readFileSync(join(project, file));
  const saved = unzipSync(savedBytes);
  assert.deepEqual(Buffer.from(saved['word/mailMerge/' + source]), readFileSync(join(project, source)));
  assert.match(Buffer.from(saved['word/settings.xml']).toString(), /w:mappedName w:val="First Name"/u);
  assert.match(Buffer.from(saved['word/settings.xml']).toString(), /w:name w:val="Given"/u);
  assert.doesNotMatch(Buffer.from(saved['word/_rels/settings.xml.rels']).toString(), /Operational-Recipients/u);
  assert.match(Buffer.from(saved['word/document.xml']).toString(), /w:instr="NEXT"/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-65-saved-merge-template.docx'), savedBytes);
  }
  await reopenSavedOffice(file, paper);
  await assertParagraphs({ Recipient: 'Previous recipient' }, activePaper, 'Saved native template reopens without replacing original cached text');
  await chooseMailings();
  await submit('筛选收件人', { 筛选列: 'Status', 包含文字: 'Active' });
  await hit('Inspect filtered recipients', enabled('收件人表'));
  await until(() => evaluate(`JSON.stringify([...document.querySelectorAll(${q(rows)})].map(row => row.cells[2].textContent))
    === '["Asha Lane","Cleo Ford","Denu Ali"]'`), 'Filtering the reopened native recipient list removes the held record');
  await closeMenu();
  template = await context.activeDocument();
  const originalFields = (await inspect()).fields;
  await hit('Preview the first recipient', enabled('预览合并结果'));
  await assertParagraphs(aLetter);
  assert.equal(await evaluate(`${ui('[data-word-merge-position] input')}.value + ${ui('[data-word-merge-position] span')}.textContent`), '1 / 3');
  await shot('docx-65-preview-first-letter');
  for(const label of ['首记录','上一收件人'])await ready(control(label)+':disabled','first filtered record disables '+label);
  await hit('Jump to the last filtered recipient',enabled('尾记录'));
  await assertParagraphs({Recipient:'Denu Ali','Merge ordinal':'3'});
  for(const label of ['尾记录','下一收件人'])await ready(control(label)+':disabled','last filtered record disables '+label);
  await shot('docx-65-preview-last-letter');
  await hit('Return to the first filtered recipient',enabled('首记录'));
  await assertParagraphs(aLetter);
  await hit('Preview the next selected recipient', enabled('下一收件人'));
  await assertParagraphs({ Recipient: 'Cleo Ford', 'Source ordinal': '3', 'Merge ordinal': '2' });
  assert.equal(await evaluate(`${ui('[data-word-merge-position] input')}.value + ${ui('[data-word-merge-position] span')}.textContent`), '2 / 3');
  await hit('Leave merge preview', enabled('预览合并结果'));
  await assertParagraphs({ Recipient: 'Previous recipient' }, activePaper, 'Template with editable field values restored');
  await ready(enabled('插入合并域'),'merge fields enabled when preview ends');
  assert.deepEqual((await inspect()).fields,originalFields);
  assert.equal((await context.host.runtime.dispatch('document.status',{id:template})).dirty,false);
  await shot('docx-65-restored-fields');
  await hit('Resume the current recipient',enabled('预览合并结果'));
  await assertParagraphs({ Recipient:'Cleo Ford','Merge ordinal':'2' });
  passed('DOCX-L2-137-preserved-template-preview');

  await captureMergeDownloads(evaluate);
  try {
    await hit('Open selected-recipient print view', enabled('打印所选收件人'));
    const printable = 'dialog.word-print-preview[open] .word-print-sheets ' + paper;
    await ready(printable, 'Real print preview displays a Word paper page');
    await assertParagraphs({ Recipient: 'Denu Ali' }, printable, 'Print preview renders the final included record');
    assert.equal(await evaluate(`document.querySelectorAll(${q(printable)}).length`), 3);
    await shot('docx-65-selected-recipient-print');
    await evaluate('document.querySelector("dialog.word-print-preview[open]").close()');

    await submit('邮件发送预览', { 邮件主题: 'Dispatch verification' });
    const email = '.word-merge-recipient-panel select[aria-label="邮件收件人"]';
    await ready(email, 'Email confirmation shows actual recipient list');
    await valueOf(email, '1');
    assert.deepEqual(await evaluate(`[...${ui(email)}.options].map(option => option.text)`),
      ['asha@example.org', 'cleo@example.org', 'denu@example.org']);
    assert.equal(await evaluate(`${ui('[data-word-merge-email-subject]')}.textContent`), 'Dispatch verification');
    assert.match(await evaluate(`${ui('[data-word-merge-email-body]')}.textContent`), /Recipient: Cleo Ford/u);
    await shot('docx-65-merged-email-preview');
    await closeMenu();

    await submit('生成信封', { 寄件地址: 'Rail Supply Dispatch\nNorth Office' });
    const envelope = await downloaded('.docx');
    const envelopeBytes = Buffer.from(envelope.base64, 'base64');
    assert.match(Buffer.from(unzipSync(envelopeBytes)['word/document.xml']).toString(), /<w:pgSz w:w="13680" w:h="5940"/u);
    const envelopeName = 'docx-65-generated-envelope.docx';
    persist(envelopeName, envelopeBytes);
    await evaluate('window.__mergeDownloads.length = 0');

    await hit('Generate separately downloadable DOCX letters', enabled('生成独立文档'));
    const separate = await downloaded('.zip');
    const separateBytes = Buffer.from(separate.base64, 'base64');
    const letters = Object.values(unzipSync(separateBytes));
    assert.equal(letters.length, 3);
    assert.match(Buffer.from(unzipSync(letters[1])['word/document.xml']).toString(), /Cleo Ford/u);
    const individualName = 'docx-65-generated-individual.docx';
    persist('docx-65-generated-individuals.zip', separateBytes);
    persist(individualName, letters[1]);

    await submit('筛选收件人', { 筛选列: '', 包含文字: '' });
    await hit('Generate one native mailing document including the Skip Record rules', enabled('生成一个文档'));
    const combined = await downloaded('.docx');
    const combinedBytes = Buffer.from(combined.base64, 'base64');
    const compiled = unzipSync(combinedBytes);
    assert.ok(!Object.keys(compiled).some(path => path.includes('/mailMerge/')));
    assert.doesNotMatch(Buffer.from(compiled['word/document.xml']).toString(), /MERGEFIELD|SKIPIF|NEXTIF/u);
    const combinedName = 'docx-65-generated-combined.docx';
    persist(combinedName, combinedBytes);
    assert.deepEqual(readFileSync(join(project, file)), savedBytes, 'merge export never overwrites the template');

    await toggleMax(false);
    await evaluate('document.querySelector(".file-panel .workspace-picker select").dispatchEvent(new Event("change", { bubbles: true }))');
    await openOffice(combinedName, paper);
    await assertParagraphs({ Recipient: 'Denu Ali' }, activePaper, 'Reopened combined native Word renders all selected records');
    assert.equal(await evaluate(`document.querySelectorAll(${q(activePaper)}).length`), 3);
    assert.equal(await evaluate(`document.querySelector(${q(body)}).innerText.includes('Recipient: Bo Chen')`), false);
    await shot('docx-65-reopened-combined');
    await toggleMax(false);
    await openOffice(individualName, paper);
    await assertParagraphs({ Recipient: 'Cleo Ford' });
    assert.equal(await evaluate(`document.querySelectorAll(${q(activePaper)}).length`), 1);
    await toggleMax(false);
    await openOffice(envelopeName, paper);
    await assertParagraphs({ 'Rail Supply Dispatch North Office': '', 'Cleo Ford Access Office 73 Signal Road Bath BA3 3AA United Kingdom': '' });
    await shot('docx-65-reopened-envelope');
    await toggleMax(false);
  } finally {
    await evaluate('window.__restoreMergeDownload?.()');
  }

  passed('DOCX-E232', 'DOCX-E233', 'DOCX-E234', 'DOCX-E235', 'DOCX-E236', 'DOCX-E237', 'DOCX-E238', 'DOCX-E239', 'DOCX-E240',
    'DOCX-E241', 'DOCX-E242', 'DOCX-E243', 'DOCX-V021', 'DOCX-V044', 'DOCX-V055', 'DOCX-V056', 'DOCX-V057', 'DOCX-V058', 'DOCX-V059', 'DOCX-V078');
}

export const resetFixtures=[mailMergeFixtures[0],mailMergeFixtures[2],'docx-78-dispatch-list.csv'];
export async function checkMergeReset(context) {
  const {setup}=await import('./check-docx-region-transfer-desktop.mjs');
  const {evaluate,mouseClick,until,valueOf,shot,passed,project}=context;
  const [file,first,second]=resetFixtures;
  const d=await setup(context,file,'merge-reset');
  await context.resize(1840,1050);
  await mouseClick('[data-office-tab="reference"]');
  await clickWordRibbon(context,'button[aria-label="打开邮件合并"]');
  const picker='.path-picker[open]';
  for (const missing of [false,true]) {
    await clickWordRibbon(context,'button[aria-label="选择收件人数据源"]:enabled');
    const input=picker+' .path-picker-toolbar input';
    await d.observe(input);
    if(missing) {
      await valueOf(input,join(project,'missing-recipients','not-a-directory'));
      await evaluate('document.querySelector('+JSON.stringify(input)+').form.requestSubmit()');
      await d.observe(picker+' .path-picker-error:not([hidden])');
      await shot('merge-unavailable-path');
    }
    await mouseClick(picker+' [aria-label="取消"]');
    await until(()=>evaluate('!document.querySelector(".path-picker[open]")'),'cancel data selection');
    await d.count(0);
    assert.deepEqual((await d.word()).mailMergeSource,d.original.mailMergeSource);
    await d.step(missing?'invalid path':'cancel picker');
  }
  const select=async name=>{
    await d.observe('.document-ribbon:not([hidden]) button[aria-label="选择收件人数据源"]:enabled');
    await mouseClick('.document-ribbon:not([hidden]) button[aria-label="选择收件人数据源"]:enabled');
    const address=picker+' .path-picker-toolbar input';
    await d.observe(address);
    await evaluate('('+function(selector,path) {
      const input=document.querySelector(selector);
      input.value=path;
      input.form.requestSubmit();
    }+')('+JSON.stringify(address)+','+JSON.stringify(project)+')');
    const row=picker+' .path-picker-row[data-path='+JSON.stringify(join(project,name))+']';
    await d.observe(row);
    await mouseClick(row);
    await d.observe(row+'[aria-selected=true]');
    await mouseClick(picker+' .path-picker-accept:enabled');
    await until(async()=>(await d.word()).mailMergeSource?.sourceName===name,'local source '+name);
    await until(()=>evaluate('!document.querySelector(".path-picker[open]")'),'recipient file picker closes');
    await d.observe('.document-ribbon:not([hidden]) button[aria-label="匹配域"]:enabled');
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  };
  const check=async (name,mapping)=>{
    const w=await d.word(),src=w.mailMergeSource;
    assert.equal(src.sourceName,name);
    assert.deepEqual(src.mappings,mapping);
    assert.deepEqual(w.blocks.map(b=>b.text),d.original.blocks.map(b=>b.text));
    assert.deepEqual([...readFileSync(join(project,name)).slice(0,3)],[239,187,191]);
    assert.equal(src.records.length,4);
    if(name===first){
      assert.deepEqual(src.columns,['Recipient','Given','Family','Organisation','Address1','Locality','Province','Postcode','Country','Email','Status','Advance','Dispatch note']);
      assert.ok(src.records.every(row=>row.length===13 && row[6]===''));
      assert.equal(src.records[0][12],'Deliver Monday, before noon.\nUse gate three.');
    }else{
      assert.deepEqual(src.columns,['Record ID','Recipient','Division']);
      assert.ok(src.records.every(row=>row.length===3));
      assert.deepEqual(src.records[0],['D-1A','Asha Lane','West yard']);
    }
    await d.step('source',{name,roles:Object.keys(mapping),columns:src.columns,count:src.records.length});
  };
  await select(first);
  await d.count(1);
  const defaults=(await d.word()).mailMergeSource.mappings;
  await check(first,defaults);
  await mouseClick('.document-ribbon:not([hidden]) button[aria-label="匹配域"]:enabled');
  const draft='.form-popover form select[aria-label="名字"]';
  await d.observe(draft);await valueOf(draft,'Organisation');
  await d.press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector(".form-popover form")'),'cancel mapping');
  await d.count(1);await check(first,defaults);
  await mouseClick('.document-ribbon:not([hidden]) button[aria-label="匹配域"]:enabled');
  const panel='.form-popover form';
  await d.observe(panel+' select[aria-label="名字"]');
  await valueOf(panel+' select[aria-label="名字"]','Given');
  await valueOf(panel+' select[aria-label="姓氏"]','Family');
  await mouseClick(panel+' button[type=submit]');
  await d.count(2);
  await until(()=>evaluate('!document.querySelector(".form-popover form")'),'field mapping accepted');
  const previous=(await d.word()).mailMergeSource.mappings;
  assert.equal(previous['First Name'],'Given');
  assert.equal(previous['Last Name'],'Family');
  await select(second);
  const message=await until(()=>evaluate('document.querySelector("#notice").innerText.includes("重新核对")&&document.querySelector("#notice").innerText'),'mapping reset alert');
  await d.step('notice',{message});
  assert.ok(message.includes('名字')&&message.includes('姓氏'));
  assert.doesNotMatch(message,/Asha|Cleo|Deliver|@/u);
  await shot('merge-reset-warning');
  await d.count(3);
  const next=(await d.word()).mailMergeSource.mappings;
  assert.deepEqual({...next},{Unique:'Record ID'});
  assert.equal(message.split('。').at(-1).split('、').length,9);
  await check(second,next);
  await d.back('撤销',2);
  await check(first,previous);
  await d.back('撤销',1);
  await check(first,defaults);
  await d.back('撤销',0);
  assert.deepEqual((await d.word()).mailMergeSource,d.original.mailMergeSource);
  await d.back('重做',1);
  await check(first,defaults);
  await d.back('重做',2);
  await check(first,previous);
  await d.back('重做',3);
  await check(second,next);
  const saved=await d.save(/^(word\/(settings\.xml|_rels\/settings.xml.rels|mailMerge\/.*)|\[Content_Types\]\.xml)$/u);
  assert.deepEqual(saved['word/document.xml'],d.before['word/document.xml']);
  assert.ok(!saved['word/mailMerge/'+first]);
  assert.deepEqual(Buffer.from(saved['word/mailMerge/'+second]),readFileSync(join(project,second)));
  await check(second,next);
  passed('WC-170');
}

export async function captureMergeDownloads(evaluate){
  await evaluate(`(() => {
    window.__mergeDownloads = [];
    const click = HTMLAnchorElement.prototype.click;
    const create = URL.createObjectURL;
    const downloads = new Map();
    URL.createObjectURL = function (blob) {
      const url = create.call(URL, blob);
      downloads.set(url, blob);
      return url;
    };
    window.__restoreMergeDownload = () => { HTMLAnchorElement.prototype.click = click; URL.createObjectURL = create };
    HTMLAnchorElement.prototype.click = function () {
      const blob = downloads.get(this.href);
      if (!this.download || !blob) return click.call(this);
      const name = this.download;
      const reader = new FileReader();
      reader.onload = () => window.__mergeDownloads.push({ name, base64: String(reader.result).split(',')[1] });
      reader.readAsDataURL(blob);
      downloads.delete(this.href);
    };
  })()`);
}

export const promptTemplates=['docx-59-interactive-field-register.docx'];
export async function checkFillMerge(c) {
  const {setup}=await import('./check-docx-region-transfer-desktop.mjs');
  const {installFields,wrap}=await import('./docx-field-engine-cases.mjs');
  const {strFromU8,strToU8,zipSync}=await import('fflate');
  const {pathToFileURL}=await import('node:url');
  const tree=process.env.MOKREW_DOCUMENT_TREE??join(process.cwd(),'dist/tree');
  const {createDocxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')));
  const [name]=promptTemplates;
  const d=await setup(c,name,'wf019',bytes=>{
    const parts=unzipSync(bytes),main='word/document.xml';
    const rows=[wrap('MERGEFIELD Key','Cached'),wrap('FILLIN "Question" \\o','Old',{style:'simple'}),
      wrap('FILLIN "Desk" \\d "Station 7"','Old desk'),wrap('FILLIN "Fixed"','Signed',{lock:true})];
    parts[main]=strToU8(installFields(rows,strFromU8(parts[main]),parts));
    const s=open(name,Buffer.from(zipSync(parts)));
    s.apply({kind:'word.setMailMergeSource',sourceName:'sites.csv',dataBase64:Buffer.from('Key\r\nNorth\r\nSouth').toString('base64')});
    const result=s.save();s.close();return result;
  });
  const source=readFileSync(join(c.project,name)),initial=await d.status();
  await c.mouseClick('[data-office-tab="reference"]');
  await clickWordRibbon(c,'button[aria-label="打开邮件合并"]');
  const form='form[aria-label="合并填空提示"]';
  const field=form+' textarea',submit=form+' button[type=submit]';
  const get=prop=>c.evaluate('document.querySelector('+JSON.stringify(form)+').'+prop);
  const check=async (i,label,value)=>{
    await d.observe(field);
    assert.ok((await get('querySelector("strong").innerText')).includes(i+' / 3'));
    assert.equal(await get('querySelector("label span").innerText'),label);
    assert.equal(await get('querySelector("textarea").value'),value);
  };
  const set=async text=>{await c.valueOf(field,text);await c.mouseClick(submit)};
  const start=async()=>{
    await d.command('生成一个文档');await check(1,'Question','Old');
  };
  const unchanged=async()=>{
    assert.equal((await d.status()).revision,initial.revision);await d.count(0);
    assert.deepEqual(readFileSync(join(c.project,name)),source);
    assert.deepEqual((await d.word()).fields.map(f=>f.result),['Cached','Old','Old desk','Signed']);
  };
  await captureMergeDownloads(c.evaluate);
  try {
    await start();await set('Discarded');await check(2,'Desk','Station 7');
    await c.mouseClick(form+' [aria-label="取消"]');
    await c.until(()=>c.evaluate('!document.querySelector('+JSON.stringify(form)+')'),'cancel merge prompt');
    await unchanged();assert.equal(await c.evaluate('window.__mergeDownloads.length'),0);
    await d.step('cancel');
    for(const i of [0,1]){
      const shared='Shared '+i,first='North '+i,second=i?'South '+i:'Station 7';
      await start();await c.shot('wf019-'+i+'-once');await set(shared);
      await check(2,'Desk','Station 7');await set(first);await check(3,'Desk','Station 7');
      await c.mouseClick(form+' [aria-label="上一个"]');await check(2,'Desk',first);await c.mouseClick(submit);
      await check(3,'Desk','Station 7');await c.shot('wf019-'+i+'-record');await set(i?second:'');
      const file=await c.until(()=>c.evaluate('window.__mergeDownloads['+i+']'),'download merged output');
      assert.match(file.name,/\.docx$/iu);
      const filename=join(c.savedChecklistSamples??c.project,'wf019-merged-'+i+'.docx');
      writeFileSync(filename,Buffer.from(file.base64,'base64'));
      const out=open(file.name,readFileSync(filename));
      const lines=out.ast().word.blocks.map(b=>b.text).filter(Boolean);
      assert.deepEqual(lines,['North',shared,first,'Signed','South',shared,second,'Signed']);
      assert.deepEqual((await out.validateSchema()).issues,[]);
      out.close();await unchanged();
      await d.step('reopen export '+i,{lines,file:file.name});
    }
    c.passed('WF-019');
  } finally {await c.evaluate('window.__restoreMergeDownload()')}
}
