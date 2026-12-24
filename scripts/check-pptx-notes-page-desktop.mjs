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
import { strFromU8, unzipSync } from 'fflate';

const fixture = 'pptx-94-native-notes-paragraph-navigation.pptx';
const part = 'ppt/notesSlides/notesSlide4.xml';
const first = 'Speaker note 4 / Report the observation.\nRetain the sensor offset on its own line.';
const repeated = 'Use the station identifier to confirm the handoff.';
const revised = 'Confirm the print copy after the handoff.';
const original = [first, '', repeated, repeated].join('\n');
const expected = [first, '', repeated, revised].join('\n');
const paper = '.office-slide-notes-page[open] .slide-surface[data-slide-print-layout="notes"]';
const notes = paper + ' textarea[aria-label="讲者备注"]';
const ribbon = '.document-ribbon:not([hidden])';
const action = label => `${ribbon} button[aria-label="${label}"]:not(:disabled)`;
const page = number => `.document-body .slide-surface[data-document-page="${number}"]:not([hidden])`;
const paragraphs = xml => xml.match(/<a:p(?:\s[^>]*)?>.*?<\/a:p>/gsu);

export const pptxNotesPageFixtures = ['regressions/' + fixture];

export async function checkPptxNotesPageDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const openPage = async () => {
    await hit('open View ribbon', '[role=tab][aria-label="视图"]');
    await hit('open the actual speaker notes paper', action('备注页'));
    await until(() => evaluate(`Boolean(${ui(notes)}) && Boolean(${ui(paper + ' .slide-surface')})`),
      'the paper displays the native slide thumbnail and the editable note box');
  };
  const read = () => evaluate(`${ui(notes)}?.value`);
  const editSlide = async number => {
    await hit('enter presentation editor', 'button.document-mode[aria-label="编辑"]');
    await hit(`select slide ${number}`, `.office-nav [data-slide-number="${number}"]`);
    await until(() => evaluate(`Boolean(${ui(page(number))})`), 'the selected slide is rendered');
  };
  const nativeDeck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const path = join(project, fixture);
  const source = unzipSync(readFileSync(path));
  const before = paragraphs(strFromU8(source[part]));

  await resize(1540, 1000);
  await openOffice(fixture, page(1));
  await editSlide(4);
  await openPage();
  assert.equal(await read(), original);
  await mouseClick(notes);
  await evaluate(`${ui(notes)}.setSelectionRange(${original.lastIndexOf(repeated)}, ${original.length})`);
  await call('Input.insertText', { text: revised });
  await until(async () => await read() === expected, 'trusted keyboard entry replaces only the final duplicate paragraph');
  assert.equal((await nativeDeck()).slides[3].notes.text, original);
  await shot('checklist-pptx-94-notes-page-typed-draft');
  await hit('apply speaker note through the paper toolbar', '.office-slide-notes-page[open] button[aria-label="应用备注"]');
  await until(async () => {
    const slide = (await nativeDeck()).slides[3];
    return slide.notes.text === expected && slide.notes.paragraphs.length === 4;
  }, 'native AST keeps the soft break, blank and duplicate paragraphs');
  await until(() => evaluate('!' + ui(paper)), 'the applied notes have refreshed the editor and closed the modal');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
  assert.deepEqual(Object.keys(source).filter(name => Buffer.compare(source[name], saved[name]) !== 0), [part]);
  const edited = paragraphs(strFromU8(saved[part]));
  assert.deepEqual(edited.slice(0, 3), before.slice(0, 3));
  assert.match(edited[0], /<a:br(?:\s|\/|>)/u);
  assert.match(edited[3], /Confirm the print copy after the handoff/u);

  await reopenSavedOffice(fixture, page(1));
  await editSlide(4);
  await openPage();
  assert.equal(await read(), expected);
  await shot('checklist-pptx-94-notes-page-saved-reopened');
  await hit('close saved notes page', '.office-slide-notes-page[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(path, join(savedChecklistSamples, 'pptx-94-notes-page-desktop-reopened.pptx'));
  }
  passed('PPTX-E340');
}

export const notesGuideFixtures=['regressions/xsd-vendor-transitions/ms-pptx-guide-attributes.pptx'];

export async function checkPptxNotesGuides(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}=context;
  const {writeFileSync}=await import('node:fs');
  const {pptxGuideDesktopDriver}=await import('./check-pptx-slide-guides-desktop.mjs');
  const g=pptxGuideDesktopDriver(context);
  const name=notesGuideFixtures[0].split('/').at(-1);
  const file=join(project,name);
  const source=unzipSync(readFileSync(file));
  const read=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'pptx-agent-ast',selector:{scope:'overview',detail:true}})).content.pptx.viewProperties;
  const toolbar='.office-slide-notes-page[open]';
  const cmd=label=>hit(label,toolbar+' button[aria-label="'+label+'"]:not(:disabled)');
  const open=async()=>{
    await g.tab('视图');
    await hit('open notes independent of the slide',action('备注页'));
    await g.wait(paper,'render the notes canvas');
  };
  const line=paper+' > .office-slide-guide';
  const inspect=()=>evaluate(`[...document.querySelectorAll('${line}')].map(n=>[n.dataset.slideGuideId,n.dataset.orientation,n.style.top,n.style.left])`);
  const record=[];
  await resize(1540,1000);
  await openOffice(name,page(1));
  await g.edit();
  const original=await read();
  assert.equal(original.showNotesGuides,false);
  assert.equal(original.showGuides,true);
  assert.deepEqual(original.guides.items.map(g=>g.id),[101,102]);
  assert.deepEqual(original.notesGuides.items.map(g=>g.id),[201]);
  record.push(original);
  await open();
  assert.deepEqual(await inspect(),[]);
  await cmd('备注页参考线');
  const starting=await inspect();
  assert.equal(starting.length,1);
  assert.deepEqual(starting[0].slice(0,2),['201','horizontal']);
  await cmd('添加垂直参考线');
  assert.equal((await inspect()).length,2);
  await cmd('关闭');
  await until(()=>evaluate('!'+ui(toolbar)),'cancel the guide draft');
  assert.deepEqual(await read(),original);
  await open();
  await cmd('添加垂直参考线');
  await cmd('应用备注');
  await until(async()=> (await read()).notesGuides.total===2,'commit notes guides');
  await g.painted();
  const changed=await read();
  assert.equal(changed.showNotesGuides,true);
  assert.deepEqual(changed.guides,original.guides);
  assert.deepEqual(changed.notesGuides.items[0],original.notesGuides.items[0]);
  assert.equal(changed.notesGuides.items[1].orientation,'vertical');
  await g.history('撤销');
  await until(async()=> (await read()).notesGuides.total===1,'undo notes guides');
  await g.painted();
  assert.deepEqual(await read(),original);
  await g.history('重做');
  await until(async()=> (await read()).notesGuides.total===2,'redo notes guides');
  await g.painted();
  assert.deepEqual(await read(),changed);
  await saveDocument();
  const saved=unzipSync(readFileSync(file));
  const changes=Object.keys(source).filter(key=>!Buffer.from(source[key]).equals(saved[key])).sort();
  assert.deepEqual(changes,['ppt/presentation.xml','ppt/viewProps.xml']);
  assert.match(strFromU8(saved['ppt/viewProps.xml']),/<p:notesViewPr>.*?showGuides="1"/su);
  await reopenSavedOffice(name,page(1));
  await g.edit();
  const cold=await read();
  assert.deepEqual(cold.notesGuides.items.map(g=>[g.id,g.orientation,g.position]),
    changed.notesGuides.items.map(g=>[g.id,g.orientation,g.position]));
  assert.deepEqual(cold.guides,original.guides);
  await open();
  const lines=await inspect();
  assert.deepEqual(lines.map(l=>l.slice(0,2)),[['201','horizontal'],['202','vertical']]);
  assert.ok(Math.abs(parseFloat(lines[1][3])-50)<.1);
  await shot('pptx-notes-guides-reopened');
  await cmd('关闭');
  if(savedChecklistSamples){
    copyFileSync(file,join(savedChecklistSamples,name));
    writeFileSync(join(savedChecklistSamples,'notes-guides.json'),JSON.stringify({original,changed,cold,lines,changes},null,2));
  }
  passed('HX-17 notes and slide guides');
}
