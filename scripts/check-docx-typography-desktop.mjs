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
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'docx-53-cedar-well-east-asian-typography.docx';
export const typographyFixtures = [name];
const paper = index => '.document-body .office-page[data-document-page="' + index + '"]';
const paragraph = index => '.document-body p[data-paragraph="word:para:' + String(5300+index).padStart(8,'0') + '"]';
const editing = '.document-ribbon:not([hidden])';
const ribbonButton = label => editing + ' button[aria-label="' + label + '"]';
const tab = label => editing + ' [role=tab][aria-label="' + label + '"]';
const form = '.form-popover form';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';

export async function checkDocxTypography({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
  click, resize, project, savedChecklistSamples, toggleMax, call, host, activeDocument }) {
  const shown = (selector,label = selector) => until(() => evaluate('Boolean(' + q(selector) + ')'), label);
  const select = async (selector, start, end) => {
    await evaluate('(() => {' +
    'const p=' + q(selector) + ';p.focus({preventScroll:true});' +
    'const node=p.firstElementChild.firstChild;' +
    'getSelection().setBaseAndExtent(node,' + start + ',node,' + end + ');' +
    'p.dispatchEvent(new PointerEvent("pointerup",{bubbles:true,button:0}));})()');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  };
  async function action(label, group) {
    const selector = ribbonButton(label);
    await shown(selector);
    const state = await evaluate(q(selector) + '.closest("[data-office-group]")?.dataset.officeGroup');
    if (state === 'overflow') {
      await click(editing + ' .office-group-overflow:not([hidden])');
      await hit('typography ribbon group from overflow', '[role=menuitem][aria-label="' + group + '"]');
      await click('.office-group-popup button[aria-label="' + label + '"]');
    } else if (state === 'collapsed') {
      await click(editing + ' .office-group-trigger[aria-label="' + group + '"]');
      await click('.office-group-popup button[aria-label="' + label + '"]');
    } else await click(selector);
  }
  const submit = fields => evaluate('(() => {' +
    'const form=' + q(form) + '; for(const [label,value] of Object.entries(' + JSON.stringify(fields) + ')) {' +
    'const field=form.querySelector("[aria-label="+JSON.stringify(label)+"]");field.value=value;' +
    'field.dispatchEvent(new Event("input",{bubbles:true}));field.dispatchEvent(new Event("change",{bubbles:true}));' +
    '}form.requestSubmit();})()');
  async function styled(selector, style, value) {
    return until(() => evaluate(q(selector) + ' && getComputedStyle(' + q(selector) + ').' + style + ' === ' + JSON.stringify(value)),
      selector + ' paints ' + style + ' ' + value);
  }
  async function gridCheck() {
    await styled(paragraph(10), 'writingMode','vertical-rl');
    const grid = await evaluate('(() => {' +
      'const p='+q(paragraph(10))+'; const style=getComputedStyle(p); const groups=[]; const first=[];' +
      'for(const x of p.querySelectorAll(":scope > span:not([data-word-soft-break])")){' +
      'const t=x.firstChild;if(!(t instanceof Text)||t.length===0)continue;const r=document.createRange();' +
      'r.setStart(t,0);r.setEnd(t,1);const a=r.getBoundingClientRect();r.setStart(t,1);r.setEnd(t,2);' +
      'const b=r.getBoundingClientRect();groups.push(a.left);first.push(Math.abs(a.top-b.top));}' +
      'const page=p.closest(".office-page");const scale=page.getBoundingClientRect().width/page.offsetWidth;'+
      'return {group:groups,character:first,lineHeight:style.lineHeight,letterSpacing:p.querySelector("span").style.letterSpacing,scale};' +
      '})()');
    assert.equal(grid.lineHeight,'32px');
    assert.equal(grid.letterSpacing,'2pt');
    assert.equal(grid.group.length,3);
    assert.ok(grid.group.slice(1).every((x,index)=>Math.abs((grid.group[index]-x)/grid.scale-32)<1), JSON.stringify(grid));
    assert.ok(grid.character.every(y=>y/grid.scale>13),JSON.stringify(grid));
  }

  await resize(1600,960);
  await openOffice(name,paper(2));
  const missingFont = '.document-pane .office-font-warning:not([hidden])';
  const source = unzipSync(readFileSync(join(project, name)));
  const specimenFace = /w:ascii="([^"]*Absent Typography Specimen 53)"/u.exec(Buffer.from(source['word/document.xml']).toString())?.[1];
  assert.ok(specimenFace, 'the test document declares its missing-font specimen');
  const missingFace = '[role=menuitem][aria-label^=' + JSON.stringify(specimenFace+' → ') + ']';
  await shown(missingFont,'Word status warns about a used face with fallback metrics');
  assert.match(await evaluate(q(missingFont)+'.textContent'),/缺失字体 [1-9]/u);
  await click(missingFont);
  await shown(missingFace,'missing-font details identify the authored family');
  await click(missingFace);
  await until(()=>evaluate('getSelection().toString().includes("Missing glyph-family")'),'locate the missing font in the document');
  assert.equal(await evaluate(q(paragraph(11)) + '.textContent'),'Missing glyph-family diagnostic specimen');
  passed('DOCX-R031');
  await gridCheck();
  passed('DOCX-R034');
  await click('button.document-mode[aria-label="编辑"]');
  await shown(editing);
  await select(paragraph(2),2,6);
  await action('竖排文字','东亚版式');
  const vertical = paragraph(2) + ' [data-word-east-vertical="normal"]';
  await styled(vertical,'writingMode','sideways-lr');
  assert.ok(await evaluate(q(vertical) + '.getBoundingClientRect().height > 2.5 * ' + q(vertical) + '.getBoundingClientRect().width'));

  await select(paragraph(3),0,2);
  await action('拼音指南','东亚版式');
  await shown(form);
  await submit({ '读音':'qīng cè', '标注语言':'zh-CN', '读音字号（pt）':'9' });
  const ruby = paragraph(3) + ' ruby';
  await shown(ruby + ' rt');
  assert.equal(await evaluate(q(ruby) + '.querySelector("rt").textContent'),'qīng cè');
  assert.equal(await evaluate(q(ruby) + '.querySelector("rt").lang'),'zh-CN');
  assert.equal(await evaluate(q(ruby) + '.firstChild.textContent'),'清册');
  await styled(ruby + ' .word-phonetic-base','color','rgb(113, 48, 74)');

  await select(paragraph(4),2,6);
  await action('双行合一','东亚版式');
  await shown(form);
  await submit({ '括号样式':'square' });
  const combine = paragraph(4) + ' [data-word-east-combine="square"]';
  await shown(combine);
  const combined = await evaluate('(() => {' +
    'const box='+q(combine)+';const lines=box.querySelectorAll(".word-east-combined-lines > span");' +
    'return [[...lines].map(x=>x.textContent),lines[1].getBoundingClientRect().top-lines[0].getBoundingClientRect().top,' +
    'getComputedStyle(box,"::before").content,getComputedStyle(box,"::after").content];})()');
  assert.deepEqual(combined[0],['四季','交接']);
  assert.ok(combined[1] > 3);
  assert.equal(combined[2],'"["');
  assert.equal(combined[3],'"]"');

  await select(paragraph(5),0,1);
  await click(tab('插入'));
  await action('首字下沉','排版');
  await shown(form);
  await submit({ '首字放置':'drop','下沉行数':'3','距正文（pt）':'6' });
  const cap = paragraph(5) + ' .word-drop-cap[data-word-drop-cap-variant=drop]';
  await shown(cap);
  assert.equal(await evaluate(q(cap) + '.textContent'),'R');
  assert.equal(await evaluate('getComputedStyle(' + q(cap) + ').float'),'inline-start');
  assert.ok(await evaluate(q(cap) + '.getBoundingClientRect().height > 45'));

  await select(paragraph(9),'Native symbol marker: '.length,'Native symbol marker: '.length);
  await action('特殊符号','符号与域');
  await shown('dialog.word-settings[open]');
  await click('dialog.word-settings button[type=submit]');
  await until(() => evaluate(q(paragraph(9)) + '?.textContent.includes("©")'),'the selected symbol paints in the actual document');

  await click(tab('开始'));
  await select(paragraph(6),0,6);
  await action('格式刷','字体');
  await shown('.document-body[data-word-format-brush]');
  await select(paragraph(7),0,6);
  const painted = paragraph(7) + ' span:first-child';
  await styled(painted,'fontStyle','italic');
  await styled(painted,'fontWeight','700');
  await styled(painted,'color','rgb(124, 41, 85)');
  assert.equal(await evaluate(q(painted) + '.textContent'),'Target');
  assert.equal(await evaluate('Boolean(document.querySelector(".document-body[data-word-format-brush]"))'),false);

  await select(paragraph(8),0,5);
  await action('段落边框','段落属性');
  await shown(form);
  const border = paragraph(8) + ' [data-word-border-edge="top"]';
  await submit({ '边框位置':'top', '边框样式':'double', '边框宽度（pt）':'1.5', '边框颜色':'#267a83' });
  await styled(border,'borderTopStyle','double');
  await select(paragraph(8),0,5);
  await action('段落边框','段落属性');
  await shown(form);
  await submit({ '边框位置':'top', '边框样式':'dashed', '边框宽度（pt）':'1.5', '边框颜色':'#267a83' });
  await styled(border,'borderTopStyle','dashed');
  await styled(border,'borderTopColor','rgb(38, 122, 131)');
  const prepared = 'A border identifies the final safety check';
  const inline = paragraph(8) + ' .document-inline-input';
  const edit = async () => {
    await select(paragraph(8),prepared.length,prepared.length);
    await call('Input.dispatchKeyEvent', {type:'keyDown', key:'F2', windowsVirtualKeyCode:113});
    await call('Input.dispatchKeyEvent', {type:'keyUp', key:'F2', windowsVirtualKeyCode:113});
    await shown(inline);
  };
  const state = await activeDocument();
  const revision = async () => (await host.runtime.dispatch('document.status',{id:state})).revision;
  const originalRevision = await revision();
  await edit();
  await call('Input.imeSetComposition',{text:'待取消',selectionStart:3,selectionEnd:3});
  assert.equal(await evaluate(q(inline) + '.value'),prepared+'待取消');
  await call('Input.imeSetComposition',{text:'',selectionStart:0,selectionEnd:0});
  assert.equal(await evaluate(q(inline) + '.value'),prepared);
  await evaluate(q(inline)+'.blur()');
  assert.equal(await revision(),originalRevision);
  passed('DOCX-E016');

  await edit();
  await call('Input.imeSetComposition',{text:'hé yàn',selectionStart:6,selectionEnd:6});
  await call('Input.imeSetComposition',{text:'核验',selectionStart:2,selectionEnd:2});
  assert.equal(await revision(),originalRevision);
  await call('Input.insertText',{text:'核验'});
  await evaluate(q(inline)+'.blur()');
  await until(() => evaluate(q(paragraph(8))+'?.textContent === '+JSON.stringify(prepared+'核验')), 'Chinese IME commits once to the selected Word paragraph');
  assert.equal(await revision(),originalRevision + 1);
  await shot('docx-53-word-typography');
  await saveDocument();
  await reopenSavedOffice(name,paper(2));
  await styled(vertical,'writingMode','sideways-lr');
  await shown(ruby + ' rt');
  assert.equal(await evaluate(q(ruby) + '.querySelector("rt").textContent'),'qīng cè');
  await shown(combine);
  await shown(cap);
  await styled(border,'borderTopStyle','dashed');
  await styled(painted,'color','rgb(124, 41, 85)');
  assert.equal(await evaluate(q(painted) + '.textContent'),'Target');
  assert.match(await evaluate(q(paragraph(9)) + '.textContent'), /©/u);
  assert.equal(await evaluate(q(paragraph(8)) + '.textContent'),prepared+'核验');
  await gridCheck();
  await shown(missingFont);
  await click(missingFont);
  await shown(missingFace,'missing-font details survive saving and reopening the source DOCX');
  await shot('docx-53-reopened-font-warning');
  await call('Input.dispatchKeyEvent', {type:'keyDown', key:'Escape', windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent', {type:'keyUp', key:'Escape', windowsVirtualKeyCode:27});
  await shot('docx-53-reopened-typography');
  const native = unzipSync(readFileSync(join(project,name)));
  const xml = Buffer.from(native['word/document.xml']).toString();
  assert.match(xml,/<w:eastAsianLayout[^>]*w:vert="1"[^>]*\/>[\s\S]*?>竖排甲乙</u);
  assert.match(xml,/<w:rt>[\s\S]*?>qīng cè<[\s\S]*?<w:rubyBase>[\s\S]*?<w:b[\s\S]*?>清册</u);
  assert.match(xml,/<w:eastAsianLayout[^>]*w:combine="1"[^>]*w:combineBrackets="square"/u);
  assert.match(xml,/<w:framePr[^>]*w:dropCap="drop"[^>]*w:lines="3"[^>]*w:hSpace="120"[\s\S]*?>R<[\s\S]*?>iver crews/u);
  assert.match(xml,/<w:sym[^>]*w:char="00A9"/u);
  assert.match(xml,/00005307"[^>]*>[\s\S]*?w:val="7C2955"[\s\S]*?>Target</u);
  assert.match(xml,/<w:top[^>]*w:val="dashed"[^>]*w:color="267A83"/u);
  assert.match(xml,/<w:docGrid[^>]*w:linePitch="480"[^>]*w:charSpace="8192"/u);
  assert.match(xml,/核验/u);
  assert.doesNotMatch(xml,/待取消|hé yàn/u);
  passed('DOCX-E015');
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'docx-typography-saved.docx'));
  passed('DOCX-E094','DOCX-E095','DOCX-E096','DOCX-E097','DOCX-E098','DOCX-E099','DOCX-E112');
  await toggleMax(false);
  await resize(1280,900);
}
