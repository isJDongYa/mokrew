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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'docx-68-south-reach-grid-and-floating-table.docx';
export const gridTableFixtures = [name];
const paper = number => '.document-body .office-page[data-document-page="' + number + '"]';
const paragraph = number => '[data-paragraph="word:para:0000680'+number+'"]';
const float = paper(1)+' table[data-word-floating-table]';
const q = selector => 'document.querySelector('+JSON.stringify(selector)+')';
const field = label => '.form-popover [aria-label='+JSON.stringify(label)+']';

function physicalTable(page, table) {
  if (!page || !table) return;
  const columns = [...page.querySelectorAll('.word-section-flow[data-columns="3"] > .word-column')];
  const passage = columns[0]?.querySelector('p[data-paragraph="word:para:00006802"][data-word-wrapped]');
  if (!passage || columns.length !== 3) return;
  const scale = page.getBoundingClientRect().width / page.offsetWidth;
  const bounds = table.getBoundingClientRect();
  const column = columns.map(item => item.getBoundingClientRect());
  const lines = [...passage.querySelectorAll('.word-wrap-interval')].map(node => {
    const interval = node.getBoundingClientRect();
    return {content:node.textContent,from:(interval.left-column[0].left)/scale,to:(interval.right-column[0].left)/scale,
      top:(interval.top-bounds.top)/scale, bottom:(interval.bottom-bounds.top)/scale};
  });
  return {
    inSourceOrder:table.parentElement.nextElementSibling===passage,
    width:bounds.width/scale, height:bounds.height/scale, offset:(bounds.left-column[0].left)/scale,
    columnWidth:column[0].width/scale, columns: columns.map(item => item.textContent),
    labels: [...table.rows].map(row => row.textContent), lines, content:passage.textContent,
  };
}

function gridGeometry(p) {
  const style = getComputedStyle(p);
  const page = p.closest('.office-page');
  const scale = page.getBoundingClientRect().width / page.offsetWidth;
  const runs = [...p.querySelectorAll('.word-run')].filter(item => item.textContent.trim());
  const first = runs[0].getBoundingClientRect(), second = runs.at(-1).getBoundingClientRect();
  const mark = getComputedStyle(runs[0]);
  return {
    pitch:Number(p.dataset.wordGridPitch), height:parseFloat(style.lineHeight), advance:parseFloat(mark.letterSpacing)||0,
    columnStep:Math.abs(first.x-second.x)/scale, flow:style.writingMode,
  };
}

export async function checkDocxGridTable({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, mouseClick,
  passed, hit, valueOf, call, toggleMax, resize, project, savedChecklistSamples, host }) {
  const exists = selector => evaluate('Boolean('+q(selector)+')');
  const locale = label => '[role=tab][aria-label='+JSON.stringify(label)+']';
  const fixture = join(project,name);
  const report = (status = '') => evaluate('('+physicalTable.toString()+')('+q(paper(1))+','+q(float)+')')
    .then(data => {
      assert.ok(data,'physical table and adjacent paragraph are rendered'+status);
      return data;
    });
  async function checkColumns(tabLabel) {
    await evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve))))');
    const geometry = await report();
    assert.deepEqual(geometry.labels,[tabLabel,'4.7 m','10:24']);
    assert.equal(geometry.inSourceOrder,true);
    assert.ok(Math.abs(geometry.offset-8)<.9,'the floating table keeps its authored 6pt offset from the first column');
    assert.ok(Math.abs(geometry.width-101.8)<1.4,'the rendered 75.6pt table includes its outside border');
    const crowded = geometry.lines.filter(line => line.top < geometry.height-1 && line.bottom > 0);
    assert.ok(crowded.length>=2,'multiple rendered text lines wrap alongside the floating table');
    assert.ok(crowded.every(line=>line.from >= geometry.offset+geometry.width+5*4/3-1),
      'no printed line crosses the table right edge or its author-defined 5pt clearance');
    assert.ok(geometry.lines.some(line=>line.top>=geometry.height && line.from<1),
      'the paragraph regains its full column width below the table');
    assert.match(geometry.columns[1],/Second column inspection/u);
    assert.match(geometry.columns[2],/Third column signoff/u);
  }
  const grid = () => evaluate('('+gridGeometry.toString()+')('+q(paper(2)+' '+paragraph(6))+')');
  const waitPage = index => until(() => exists(paper(index)+' [data-paragraph]'), 'the numbered native inspection page '+index);
  const command = label => 'button[data-office-command-id='+JSON.stringify(label)+']:not(:disabled)';
  const xml = file => Buffer.from(unzipSync(readFileSync(file))['word/document.xml']).toString();

  await resize(1560,960);
  await openOffice(name,paper(1));
  await waitPage(1);
  await checkColumns('Gate A');
  const original = xml(fixture);
  const docId = await activeDocument();
  const ast = (await host.runtime.dispatch('document.preview',{id:docId,view:'workbench'})).content.word;
  const table = ast.blocks.find(block => block.type==='table');
  assert.deepEqual(table.width,{type:'points',value:75.6});
  assert.deepEqual(table.floatingPosition,{
    horizontal:{anchor:'text',offset:6},vertical:{anchor:'text',offset:0},
    distances:{left:4,right:5,top:0,bottom:5},allowOverlap:false,
  });
  await shot('docx-68-float-three-columns-initial');

  await hit('enable native Word editor','button.document-mode[aria-label="编辑"]');
  await until(() => exists('.document-ribbon:not([hidden])'),'native Docx edit mode is active');
  const entry = float+' p[data-paragraph]';
  await evaluate('(() => {const p='+q(entry)+';const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);const t=walker.nextNode();'+
    'p.focus({preventScroll:true});getSelection().setBaseAndExtent(t,0,t,t.data.length);p.dispatchEvent(new PointerEvent("pointerup",{bubbles:true,button:0}));})()');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'F2',code:'F2',windowsVirtualKeyCode:113});
  const tableInput = entry+' .document-inline-input';
  await until(() => evaluate('document.activeElement==='+q(tableInput)),'the native floating table cell was selected for input');
  await call('Input.insertText',{text:'Gate B'});
  await evaluate(q(tableInput)+'.blur()');
  await until(() => evaluate(q(float)+'?.rows[0]?.textContent==="Gate B"'),'the floating table reflects its native AST edit');
  await checkColumns('Gate B');

  await waitPage(2);
  await until(() => exists(paper(2)+' '+paragraph(6)), 'the compact vertical grid lives on the annex page');
  await evaluate(q(paper(2)+' '+paragraph(6))+'.scrollIntoView({block:"center"})');
  await mouseClick(paper(2)+' '+paragraph(6)+' .word-run');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  await hit('open page layout commands',locale('页面'));
  assert.ok(Math.abs((await grid()).height-24)<.3,'18pt authored grid pitch is painted in the vertical annex');
  await clickWordRibbon({evaluate,mouseClick,until},command('Paper and grid'));
  assert.equal(await evaluate(q(field('网格类型'))+'.value'),'lines');
  await valueOf(field('网格类型'),'linesAndChars');
  await valueOf(field('网格行距（pt）'),'24');
  await valueOf(field('附加字距（pt）'),'2');
  await mouseClick('.form-popover button[type=submit]');
  await until(async () => (await grid()).pitch===24,'the new grid pitch is painted after the native update');
  const review = await grid();
  assert.equal(review.flow,'vertical-rl');
  assert.ok(Math.abs(review.height-32)<.3);
  assert.ok(Math.abs(review.columnStep-32)<1.1,'vertical lines snap to 24pt physical steps');
  assert.ok(Math.abs(review.advance-8/3)<.25,'native character pitch adds 2pt to the vertical run');
  assert.equal(await evaluate(q(paper(1)+' '+paragraph(1))+'.hasAttribute("data-word-grid-pitch")'),false);
  await shot('docx-68-edit-vertical-grid');
  await saveDocument();

  const archive = xml(fixture);
  const floatMarkup = data => data.match(/<w:tblpPr\b[^>]*\/>/u)?.[0];
  assert.equal(floatMarkup(archive),floatMarkup(original));
  const cell = archive.match(/<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/u)?.[1] ?? '';
  const cellText = [...cell.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(match=>match[1]).join('');
  assert.equal(cellText,'Gate B');
  assert.match(archive,/<w:docGrid\b[^>]*w:type="linesAndChars"[^>]*w:linePitch="480"[^>]*w:charSpace="8192"/u);
  await reopenSavedOffice(name,paper(1));
  await checkColumns('Gate B');
  await waitPage(2);
  const reopenedGrid = await grid();
  assert.deepEqual([reopenedGrid.pitch,reopenedGrid.flow],[review.pitch,review.flow]);
  for (const value of ['height','columnStep','advance']) assert.ok(Math.abs(reopenedGrid[value]-review[value])<.6);
  await shot('docx-68-grid-and-floating-table-saved');
  if (savedChecklistSamples) copyFileSync(fixture,join(savedChecklistSamples,'docx-grid-table-saved.docx'));
  passed('DOCX-P154','DOCX-E132','DOCX-V107');
  await toggleMax(false);
  await resize(1280,900);
}
