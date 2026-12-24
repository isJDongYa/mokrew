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
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { unzipSync } from 'fflate';

const transitional = 'docx-67-intake-transitional.docx';
const convertedStrict = 'docx-67-intake-transitional-strict.docx';
const strict = 'docx-67-calibration-strict.docx';
const convertedTransitional = 'docx-67-calibration-strict-transitional.docx';
const overlay = 'docx-67-overlay-vml.docx';
const intake = 'Bay 67 Intake Reading Notice';
const calibration = 'Bay 67 Calibration Notice';
const handover = 'The Bay 67 instrument handover is recorded.';
const paper = '.document-body .office-page[data-document-page="1"]';
const dialog = '.word-conformance-dialog[open]';
const ribbon = '.document-ribbon:not([hidden])';

export const wordConformanceFixtures = [transitional, strict, overlay];

export async function checkDocxConformance(context) {
  const { openOffice, activeDocument, evaluate, until, shot, hit, click, valueOf, toggleMax, project, savedChecklistSamples,
    host, ui, waitForForm, passed, saveDocument, reopenSavedOffice, tree } = context;
  const bytes = name => readFileSync(join(project, name));
  const shown = (selector, ...text) => until(() => evaluate(JSON.stringify(text) + '.every(text => ' + ui(selector)
    + '?.innerText.includes(text))'), text.join(', ') + ' are painted');
  const button = label => dialog + ' button[aria-label=' + JSON.stringify(label) + ']';
  const validate = async family => {
    const id = await activeDocument();
    const { content } = await host.runtime.dispatch('document.preview', { id, view:'word-schema-validation' });
    assert.deepEqual([content.family, content.invalidParts, content.issueCount], [family, 0, 0]);
  };
  const edit = async () => {
    const state=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    if(state.mode!=='edit')await hit('show the editable Word ribbon', '.document-mode[aria-label="编辑"]').catch(async error=>{
      await shot('unexpected-mode');
      console.log('Mode',state.mode,await evaluate('Array.from(document.querySelectorAll(".document-mode"),e=>[e.getAttribute("aria-label"),e.disabled,e.offsetWidth])'));
      throw error;
    });
    await until(() => evaluate('Boolean(' + ui(ribbon) + ')'), 'the Word ribbon has loaded');
  };
  const convert = async () => {
    await click('.office-file-menu');
    await hit('open the conformance conversion report', '[role=menuitem][aria-label="转换一致性类别"]');
  };
  const saveCopy = async name => {
    await hit('choose where to save the validated conversion', button('保存转换副本'));
    const picker = '.path-picker[open]';
    const accept = picker + ' .path-picker-accept:not(:disabled)';
    await until(() => evaluate('Boolean(' + ui(accept) + ')'), 'the converted Word copy has an available path');
    assert.equal(await evaluate(ui(picker + ' .path-picker-details input') + '?.value'), name);
    await click(accept);
    await until(() => evaluate('Boolean(' + ui('.tab[data-active=true] button[aria-label=' + JSON.stringify(name) + ']')
      + ' && ' + ui(paper) + ')'), 'the converted native Word file is reopened');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive:true });
      copyFileSync(join(project,name), join(savedChecklistSamples,name));
    }
  };
  const picture = () => until(() => evaluate(ui(paper + ' img[src]') + '?.naturalWidth > 0'), 'paint the original calibration figure');

  await openOffice(transitional, paper);
  const intakeSource = bytes(transitional);
  await shown(paper, intake);
  await picture();
  await edit();
  const intakeId = await activeDocument();
  await hit('show the Insert ribbon', '[role=tab][aria-label="插入"]');
  await hit('insert a native source paragraph', ribbon + ' button[aria-label="插入段落"]');
  await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'the editable paragraph form is visible');
  await valueOf('.form-popover textarea', handover);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  await shown(paper, handover);

  const sourceStatus=()=>host.runtime.dispatch('document.status',{id:intakeId});
  const native=host.runtime.tree.startById('mokrew.document.docx').get(intakeId).native;
  const root=native.ast();
  const rows=[];
  const digest=data=>createHash('sha256').update(data).digest('hex');
  const record=async step=>{
    const {revision,historyNode,cursor,dirty}=await sourceStatus();
    rows.push({step,revision,historyNode,cursor,dirty,sameRoot:native.ast()===root,
      source:digest(bytes(transitional)),copy:existsSync(join(project,convertedStrict))?digest(bytes(convertedStrict)):null});
    return rows.at(-1);
  };
  const live=await record('edited');
  assert.ok(live.dirty && !live.copy);
  await convert();
  await shown(dialog, '当前类别 · Transitional', '目标类别 · Strict', '已通过目标 XML 模式验证', '受影响的部件',
    '关系类型', '布尔词法值 · 2', '_rels/brief.xml.rels', 'brief.xml');
  await shot('checklist-docx-67-transition-report-to-strict');
  await click(button('关闭'));
  await until(()=>evaluate('!'+ui(dialog)),'cancel conversion');
  const cancelled=await record('cancelled');
  assert.deepEqual(cancelled,{...live,step:'cancelled'});
  for(const [action,offset] of [['撤销',-1],['重做',0]]){
    await hit(action,'.office-quick-actions button[aria-label="'+action+'"]:enabled');
    await until(async()=>(await sourceStatus()).cursor===live.cursor+offset,'one history step '+action);
    await until(async()=>await evaluate(ui(paper)+'.innerText.includes('+JSON.stringify(handover)+')')===(offset===0),
      'paper updated '+action);
    await record(action);
  }
  assert.equal(rows.at(-1).historyNode,live.historyNode);
  const beforeCopy=native.ast();
  await convert();
  await shown(dialog,'当前类别 · Transitional','目标类别 · Strict','已通过目标 XML 模式验证');
  await saveCopy(convertedStrict);
  await shown(paper, intake, handover, 'Canal operations', 'Override text:', 'Check synchronization:');
  await picture();
  await validate('strict');
  assert.notEqual(await activeDocument(), intakeId);
  assert.deepEqual(bytes(transitional), intakeSource);
  const strictCopy = unzipSync(bytes(convertedStrict));
  assert.deepEqual(strictCopy['media/calibration.png'], unzipSync(intakeSource)['media/calibration.png']);
  const internal = Buffer.from(strictCopy['brief.xml']).toString();
  assert.match(internal, /<w:b w:val="true"\/>/u);
  assert.match(internal, /w:conformance="strict"/u);
  await shot('checklist-docx-67-converted-strict-reopened');
  assert.equal(native.ast(),beforeCopy);
  const fork=await record('converted');
  assert.equal(fork.historyNode,live.historyNode);
  assert.ok(fork.dirty && fork.copy && fork.source===live.source);
  await hit('resume the original tab','.tab button.title[aria-label='+JSON.stringify(transitional)+']');
  await until(async()=>await activeDocument()===intakeId,'return to the original document');
  await shown(paper,intake,handover);
  await saveDocument();
  await until(async()=>!(await sourceStatus()).dirty,'ordinary save of the original');
  const ordinary=await record('ordinary');
  assert.equal(ordinary.copy,fork.copy);
  assert.notEqual(ordinary.source,live.source);
  if(savedChecklistSamples){
    copyFileSync(join(project,transitional),join(savedChecklistSamples,'ordinary.docx'));
    writeFileSync(join(savedChecklistSamples,'branches.json'),JSON.stringify({
      build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),rows},null,2));
  }
  await reopenSavedOffice(transitional,paper);
  await shown(paper,intake,handover);
  await validate('transitional');
  await picture();
  await shot('ordinary-reopened');
  await toggleMax(false);

  await openOffice(strict, paper);
  const strictSource = bytes(strict);
  await shown(paper, calibration);
  await edit();
  await convert();
  await shown(dialog, '当前类别 · Strict', '目标类别 · Transitional', '已通过目标 XML 模式验证', '关系类型');
  await shot('checklist-docx-67-transition-report-to-transitional');
  await saveCopy(convertedTransitional);
  await shown(paper, calibration, 'Canal operations');
  await validate('transitional');
  assert.deepEqual(bytes(strict), strictSource);
  assert.match(Buffer.from(unzipSync(bytes(convertedTransitional))['brief.xml']).toString(), /w:conformance="transitional"/u);
  await shot('checklist-docx-67-converted-transitional-reopened');
  await toggleMax(false);

  await openOffice(overlay, paper);
  const original = bytes(overlay);
  await shown(paper, 'Bay 67 Legacy Overlay Notice');
  await picture();
  await edit();
  await convert();
  await shown(dialog + ' [data-word-conversion-issue="legacy-markup"]', '旧版兼容标记', 'brief.xml', 'v:rect');
  assert.equal(await evaluate('Boolean(' + ui(button('保存转换副本')) + ')'), false);
  assert.deepEqual(bytes(overlay), original);
  await shot('checklist-docx-67-legacy-conversion-blocked');
  await click(button('关闭'));
  await toggleMax(false);
  passed('DOCX-E293');
}
