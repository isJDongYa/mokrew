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
import { inspectRegularSave } from './xlsx-review-panel.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { xlsxReviewFixture } from './check-xlsx-review.mjs';

export const xlsxReviewFixtures = [xlsxReviewFixture];

const layoutFixture='xlsx-56-review-layout.xlsx';
const ribbonFixture='xlsx-56-review-ribbon.xlsx';
export const xlsxNoteLayoutFixtures=[{source:xlsxReviewFixture,name:layoutFixture}];
export const xlsxReviewRibbonFixtures=[{source:xlsxReviewFixture,name:ribbonFixture}];

export async function checkXlsxNoteLayout({activeDocument,call,evaluate,hit,host,mouseClick,mousePoint,openOffice,pressEnter,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const grid = '.worksheet-grid:not([hidden])';
  const name = '.worksheet-formula-editing > input:first-child';
  const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const marker = ref=>cell(ref)+' .worksheet-review-marker';
  const bubble = ref=>grid+' .worksheet-note-bubble:not([hidden])[data-note-cell='+JSON.stringify(ref)+']';
  const selected = '.worksheet-tab[aria-label="Inventory"][aria-selected="true"]';
  const filename = join(project,layoutFixture);
  const original = unzipSync(readFileSync(filename));
  const wait = (selector,detail)=>until(()=>evaluate('Boolean('+ui(selector)+')'),detail);
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const review = async()=>{
    const {content} = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    return content.workbook.sheets[0].review;
  };
  const note = async()=>(await review()).classicComments.find(note=>note.ref==='B4');
  const readCells = async()=>{
    const {content} = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:4,rowCount:5,columnStart:1,columnCount:5});
    return content.rows.flatMap(row=>row.cells).map(({ref,value,rawValue,textKind,formula,styleId})=>[ref,value,rawValue,textKind,formula,styleId]);
  };
  const at = (type,point,buttons=0)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons,clickCount:1});
  const escape = async()=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  };
  const currentGrid = async()=>{
    const revision = String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),'grid catches up with the native note state');
  };
  async function context(caption) {
    await currentGrid();
    const point = await mousePoint(marker('B4'));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'right',buttons:0,clickCount:1});
    const item = '[role=menuitem][aria-label='+JSON.stringify(caption)+']:not(:disabled)';
    await wait(item,caption+' is available from the native note context');
    await mouseClick(item);
  }
  const geometry = ()=>evaluate(ui(bubble('B4'))+'?.getBoundingClientRect().toJSON()');
  const selection = ()=>evaluate(ui(name)+'?.value');
  async function drag(handle,dx,dy,cancel=false) {
    const control = bubble('B4')+'[data-layout] [data-note-handle='+JSON.stringify(handle)+']';
    await wait(control,'show the '+handle+' note layout control');
    const start = await mousePoint(control),end = {x:start.x+dx,y:start.y+dy};
    const previous = await geometry();
    await at('mousePressed',start,1);
    await at('mouseMoved',end,1);
    await wait(bubble('B4')+'[data-dragging]','the real drag shows a note geometry preview');
    const next = await geometry();
    assert.ok(Math.abs(next.x-previous.x)+Math.abs(next.width-previous.width)>15);
    if (cancel) await escape();
    await at('mouseReleased',end);
    return previous;
  }

  await resize(1600,980);
  await openOffice(layoutFixture,grid);
  await hit('edit the sample containing a classic note and a thread','.document-mode[aria-label="编辑"]');
  await wait(name,'the native worksheet accepts cell selection');
  await wait(selected,'the inventory worksheet is active');
  await pressEnter(name,'B4');
  await wait(cell('B4')+'.worksheet-active-cell','B4 is selected before previewing the note');
  const base = await status(),scope = await readCells(),nativeOriginal = await note(),threads = (await review()).conversations;
  assert.equal(nativeOriginal.visible,false);
  await currentGrid();
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(cell('A3'))});
  await evaluate(`document.addEventListener('pointerover',event=>{if (event.target.closest?.('.worksheet-review-marker')) window.lastNoteHover = [event.buttons,event.pointerType,event.target.outerHTML]},true)`);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(marker('B4'))});
  try {
    await wait(bubble('B4')+'[data-annotation="note"]','hover previews the authored classic note');
  } catch(error) {
    const info=await evaluate(`({hover:window.lastNoteHover,mode:${ui(grid)}?.dataset.entryMode,
      marker:${ui(marker('B4'))}?.getBoundingClientRect().toJSON(),layer:${ui(grid+' .worksheet-note-layer')}?.outerHTML.slice(0,1400)})`);
    throw new Error(error.message+' '+JSON.stringify(info),{cause:error});
  }
  assert.match(await evaluate(ui(bubble('B4'))+'?.innerText'),/Mira Lee.*Original supplier note/su);
  assert.equal(await evaluate('Boolean('+ui('.sheet-review')+')'),false);
  await mousePoint(grid+' .worksheet-fill-handle:not([hidden])');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(marker('B8'))});
  await wait(bubble('B8')+'[data-annotation="thread"]','the other marker previews its own thread');
  assert.match(await evaluate(ui(bubble('B8'))+'?.innerText'),/Confirm the opening order/u);
  assert.equal(await selection(),'B4');
  assert.equal((await status()).revision,base.revision);
  await context('显示备注');
  await until(async()=>(await note()).visible,'the native VML note remains visible when the pointer leaves');
  await wait(bubble('B4'),'the pinned original note remains in the worksheet');
  const line = grid+' .worksheet-note-line:not([hidden])';
  const first = await geometry();
  const wheelAt = await mousePoint(cell('A7'));
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...wheelAt,deltaX:0,deltaY:28});
  await until(async()=>{
    const viewport=await geometry();
    return viewport && viewport.y<first.y-10;
  },'the pinned note follows its source at the next scroll position');
  assert.ok(await evaluate('parseFloat('+ui(line)+'?.style.width)>2'));
  await pressEnter(name,'B4');
  assert.equal(await selection(),'B4');
  await context('调整备注位置与大小');
  const originalLayout = await drag('move',34,16,true);
  await until(async()=>Math.abs((await geometry())?.x-originalLayout.x)<1,'Escape restores the original outline');
  assert.deepEqual((await note()).anchor,nativeOriginal.anchor);
  await drag('move',34,16);
  await until(async()=>JSON.stringify((await note()).anchor)!==JSON.stringify(nativeOriginal.anchor),'releasing commits a new VML note position');
  const moved = await note();
  await context('调整备注位置与大小');
  await drag('both',38,18);
  await until(async()=>JSON.stringify((await note()).anchor.to)!==JSON.stringify(moved.anchor.to),'resizing alters the VML end point');
  const enlarged = await note();
  assert.deepEqual(enlarged.anchor.from,moved.anchor.from);
  assert.equal(enlarged.text,nativeOriginal.text);
  assert.equal(enlarged.author,nativeOriginal.author);
  assert.equal(await selection(),'B4');
  const history = caption=>hit(caption,'.office-quick-actions button[aria-label='+JSON.stringify(caption)+']:not(:disabled)');
  await history('撤销');
  await until(async()=>JSON.stringify((await note()).anchor)===JSON.stringify(moved.anchor),'undo restores the moved size');
  await history('重做');
  await until(async()=>JSON.stringify((await note()).anchor)===JSON.stringify(enlarged.anchor),'redo restores the enlarged layout');
  await context('隐藏备注');
  await until(async()=>!(await note()).visible,'hide the note without changing the text or its outline');
  assert.equal((await note()).text,nativeOriginal.text);
  assert.deepEqual((await note()).anchor,enlarged.anchor);
  await history('撤销');
  await until(async()=>(await note()).visible,'undo reveals the same note layout');
  await currentGrid();
  await shot('xlsx-visual-093-pinned-note-and-connector');
  await saveDocument();
  const saved = unzipSync(readFileSync(filename));
  for (const part of Object.keys(original).filter(name=>/^xl\/(comments|threadedComments)\//u.test(name))) assert.deepEqual(saved[part],original[part],part);
  await reopenSavedOffice(layoutFixture,grid);
  await wait(bubble('B4'),'the saved native note reopens pinned to its cell');
  assert.deepEqual(await note(),enlarged);
  assert.deepEqual((await review()).conversations,threads);
  assert.deepEqual(await readCells(),scope);
  await mouseClick(marker('B4'));
  await wait('.sheet-review .sheet-review-note','clicking the saved marker still opens the regular review');
  if (savedChecklistSamples) copyFileSync(filename,join(savedChecklistSamples,'xlsx-visual-093-native-note-layout-reopened.xlsx'));
  console.log('XLSX-092 XLSX-093: classic and threaded hover, source and fill hit regions, native note layout, history and saved reopen verified.');
}

export async function checkXlsxReview({ activeDocument,host,openOffice, reopenSavedOffice, readable, saveDocument, evaluate, ui, until, shot, hit, click,
  resize, toggleMax, pressEnter, project, savedChecklistSamples, passed }) {
  const grid = '.worksheet-grid';
  const panel = '.sheet-review';
  const body = panel + ' .sheet-review-body';
  const nav = panel + ' .sheet-review-navigation';
  const note = panel + ' .sheet-review-note';
  const thread = panel + ' .sheet-review-thread';
  const namebox = '.worksheet-formula > input:first-child';
  const td = cell => grid + ' td[data-cell=' + JSON.stringify(cell) + ']';
  const marker = cell => td(cell) + ' button.worksheet-review-marker';
  const within = action => panel + ' button[aria-label=' + JSON.stringify(action) + ']';
  const fixturePath = join(project, xlsxReviewFixture);
  const close = () => click(panel + ' header button');
  const picture = async name => {
    await until(() => evaluate(ui(panel) + '?.getAnimations().every(animation => animation.playState === \"finished\")'),
      'panel is painted at full opacity');
    await shot(name);
  };
  const select = async reference => {
    await pressEnter(namebox, reference);
    await until(() => evaluate('Boolean(' + ui(td(reference) + '.worksheet-active-cell') + ')'), 'select ' + reference);
  };
  async function paint(sheet, cell) {
    await until(() => evaluate(ui(nav) + '?.querySelector("strong")?.textContent === ' + JSON.stringify(sheet + '!' + cell)
      + ' && ' + ui(td(cell)) + '?.classList.contains("worksheet-active-cell")'),
      'the one review navigator and the real grid select ' + sheet + '!' + cell);
    assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(panel) + ').length'), 1);
  }
  async function navigate(label, sheet, cell) {
    await hit('use the review navigator to open ' + sheet + '!' + cell, within(label));
    await paint(sheet, cell);
  }
  async function form(text) {
    const textarea = ui(body + ' textarea');
    await until(() => evaluate('Boolean(' + textarea + ')'), 'show the native review text editor');
    await evaluate('(() => { const input = ' + textarea + '; input.value = ' + JSON.stringify(text)
      + '; input.dispatchEvent(new Event("input", { bubbles: true })); })()');
    await hit('apply the native review command', body + ' button[type=submit]:not(:disabled)');
    await until(() => evaluate('!' + textarea + ' && ' + ui(body) + '?.textContent.includes(' + JSON.stringify(text) + ')'),
      'show the rendered native mutation in the same review navigator');
  }
  async function inspectThread(cell, count, done) {
    await hit('open the annotated thread cell ' + cell, marker(cell));
    await paint('Inventory', cell);
    await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(thread + ' .sheet-review-message') + ').length === ' + count
      + ' && ' + ui(thread) + '?.dataset.resolved === ' + JSON.stringify(String(done))), 'show the thread and resolved state');
  }

  await resize(1680, 1000);
  await openOffice(xlsxReviewFixture, grid);
  const original = unzipSync(readFileSync(fixturePath));
  await hit('open the legacy note marker', marker('B4'));
  await paint('Inventory', 'B4');
  assert.equal(await evaluate(ui(marker('B4')) + '?.textContent'), '');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Original supplier note');
  await navigate('下一条批注或备注', 'Inventory', 'B8');
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(thread + ' .sheet-review-message[data-parent]') + ').length'), 2);
  await navigate('下一条批注或备注', 'Deliveries', 'D7');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Delivery cutoff stays at noon');
  await navigate('上一条批注或备注', 'Inventory', 'B8');
  await navigate('上一条批注或备注', 'Inventory', 'B4');
  await close();

  await hit('switch the workbook to native edit mode', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'editable workbook surface');
  const messages=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'xlsx-agent-ast',
    selector:{scope:'objects',sheetId:'workbook:sheet:1'}})).content.xlsx.items.filter(item=>item.kind==='threadedComment');
  assert.equal(messages.length,3);
  assert.equal(new Set(messages.map(message=>message.personId)).size,3);
  const reports=await inspectRegularSave({activeDocument,host,evaluate,hit,until,shot},fixturePath,'xlsx-56-thread-review');
  for(const [i,action] of ['可能丢失','保留原样'].entries()){
    assert.ok(reports[i].includes(action+' · workbook:sheet:1!B8 · threaded-comment'));
    assert.doesNotMatch(reports[i],/opening order|Mira Lee|userId|providerId/);
  }
  await hit('open the same legacy note in edit mode', marker('B4'));
  await hit('edit the classic note', within('编辑备注'));
  assert.equal(await evaluate(ui(body + ' textarea') + '.value'), 'Original supplier note');
  await form('Supplier note updated on desktop');
  assert.equal(await evaluate(ui(note + ' strong') + '.textContent'), 'Mira Lee');
  await picture('xlsx-56-native-note-edited');
  await close();

  await select('C4');
  await hit('open the Review ribbon', '.document-ribbon [role=tab][aria-label="审阅"]');
  await hit('add a classic note to the active native cell', '.document-ribbon button[aria-label="新建批注"]:not(:disabled)');
  await form('Check the secondary supplier record');
  await paint('Inventory', 'C4');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Check the secondary supplier record');
  await picture('xlsx-56-native-note-created');
  await close();

  await select('C6');
  await hit('open the Review ribbon', '.document-ribbon [role=tab][aria-label="审阅"]');
  await hit('open comment threads from the ribbon', '.document-ribbon button[aria-label="批注对话"]');
  await hit('create a threaded comment on the active cell',within('新建批注对话'));
  await form('Open a second comment from desktop');
  await paint('Inventory', 'C6');
  await navigate('下一条批注或备注', 'Inventory', 'B8');
  await hit('reply within the selected native thread', within('回复批注'));
  await form('Desktop reply to the opening order');
  await hit('resolve the selected existing thread', within('解决批注'));
  await until(() => evaluate(ui(thread) + '?.dataset.resolved === "true" && !' + ui(within('回复批注'))),
    'show resolved state and preserve the displayed reply chain');
  await picture('xlsx-56-native-thread-resolved');
  await close();
  await saveDocument();
  const saved = unzipSync(readFileSync(fixturePath));
  const secondNotes = Object.keys(original).find(path => /comments\/comment2\.xml$/u.test(path));
  assert.ok(secondNotes);
  assert.deepEqual(saved[secondNotes], original[secondNotes]);
  const authoredNote = Object.keys(saved).find(path => /comments\/comment1\.xml$/u.test(path));
  assert.ok(authoredNote);
  assert.match(Buffer.from(saved[authoredNote]).toString(), /ref="C4"[^>]*>[\s\S]*?Check the secondary supplier record/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(fixturePath, join(savedChecklistSamples, xlsxReviewFixture));
  }

  await reopenSavedOffice(xlsxReviewFixture, grid);
  await inspectThread('B8', 4, true);
  assert.ok(await evaluate(ui(thread) + '?.textContent.includes("Desktop reply to the opening order")'));
  const links = await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(thread + ' .sheet-review-message') + '),'
    + ' node => [node.dataset.message, node.dataset.parent, node.querySelector("strong")?.textContent])');
  assert.equal(links[1][1], links[0][0]);
  assert.equal(links[2][1], links[1][0]);
  assert.equal(links[3][1], links[0][0]);
  assert.deepEqual(links.map(([, , author]) => author), ['Mira Lee', 'Jon Yu', 'Ada Ng', 'mokrew']);
  await picture('xlsx-56-native-thread-reopened');
  await close();
  await inspectThread('C6', 1, false);
  assert.ok(await evaluate(ui(thread) + '?.textContent.includes("Open a second comment from desktop")'));
  await navigate('上一条批注或备注', 'Inventory', 'C4');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Check the secondary supplier record');
  await navigate('上一条批注或备注', 'Inventory', 'B4');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Supplier note updated on desktop');
  await close();

  await hit('edit the reopened workbook to show the Find ribbon', 'button.document-mode[aria-label="编辑"]');
  await hit('open the Home ribbon', '.document-ribbon [role=tab][aria-label="开始"]');
  await hit('search notes and threaded comments', '.document-ribbon [data-office-command-id="Find"]:not(:disabled)');
  await hit('open Find from the Find menu','[role=menuitem][aria-label="查找"]');
  const search = '.sheet-find-dialog[open]';
  await hit('expand the searchable fields',search+' button[aria-label="选项"]');
  const mode = search + ' select[aria-label="查找对象"]';
  await until(() => evaluate('Boolean(' + ui(mode) + ')'), 'the reopened workbook Find dialog is visible');
  const field = ui(search + ' input[aria-label="查找内容"]');
  await evaluate(`${ui(mode)}.value = 'annotation'; ${ui(mode)}.dispatchEvent(new Event('input', { bubbles: true }))`);
  async function findReview(text, reference, label) {
    await evaluate(`(() => {
      const control = ${field};
      control.value = ${JSON.stringify(text)};
      control.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await hit('search the saved native review entries', search + ' button[aria-label="查找全部"]:not(:disabled)');
    const match = search + ' [data-sheet-find-cell=' + JSON.stringify(reference) + ']';
    await until(() => evaluate(`${ui(search + ' .sheet-find-status')}?.dataset.sheetFindCount === '1'
      && ${ui(match + ' .sheet-find-before')}?.textContent.includes(${JSON.stringify(text)})`), 'find the saved ' + label);
    await hit('select the native search match', match);
    await until(() => evaluate('Boolean(' + ui(td(reference) + '.worksheet-active-cell') + ')'),
      'the search selects the native review anchor ' + reference);
    await shot('xlsx-56-find-reopened-' + label);
  }
  await findReview('Supplier note updated on desktop', 'B4', 'legacy-note');
  await findReview('Desktop reply to the opening order', 'B8', 'threaded-comment');
  await hit('close the review search', search + ' button[aria-label="关闭"]');
  await readable('restore the initial reading mode after searching review entries');
  await toggleMax(false);
  await resize(1280, 900);
  passed('XLSX-R022','XLSX-R054','XLSX-E279','XLSX-E280','XLSX-E281','XLSX-E282','XLSX-E283','XLSX-E284');
}

async function checkReviewMarker(evaluate, ui, selector) {
  const box = await evaluate(`(() => {
    const marker = ${ui(selector)}, style = getComputedStyle(marker, '::before');
    const hit = marker.getBoundingClientRect(), cell = marker.closest('td').getBoundingClientRect();
    return { zoom: marker.currentCSSZoom, width: parseFloat(style.width), height: parseFloat(style.height),
      color: style.backgroundColor, shape: style.clipPath, hitWidth: hit.width, hitHeight: hit.height,
      top: hit.top - cell.top, end: cell.right - hit.right };
  })()`);
  assert.equal(box.color, 'rgb(215, 38, 36)');
  assert.ok(box.shape.startsWith('polygon') && Math.abs(box.top) <= 2 && Math.abs(box.end) <= 2, JSON.stringify(box));
  // The pseudo-element reports CSS pixels. The hit rectangle includes worksheet zoom.
  // Chromium lays out both on a 1/64-pixel grid.
  for (const [actual, expected] of [[box.width * box.zoom, 6], [box.height * box.zoom, 6],
    [box.hitWidth, 11], [box.hitHeight, 11]]) {
    assert.ok(Math.abs(actual - expected * box.zoom) <= 1 / 64 + 1e-5, JSON.stringify(box));
  }
}

export async function checkXlsxReviewRibbon({activeDocument,call,evaluate,hit,host,mouseClick,mousePoint,openOffice,pressEnter,readable,resize,shot,ui,until,passed}){
  const grid='.worksheet-grid:not([hidden])',editor='.sheet-review[data-note-editor]',nav='.sheet-review-navigation';
  const cell=ref=>grid+' td[data-cell="'+ref+'"]', marker=ref=>cell(ref)+' .worksheet-review-marker';
  const bubble=ref=>grid+' .worksheet-note-bubble:not([hidden])[data-note-cell="'+ref+'"]';
  const ribbon=label=>'.document-ribbon button[aria-label="'+label+'"]';
  const item=label=>'[role=menu] button[aria-label="'+label+'"]';
  const stable=()=>new Promise(resolve=>setTimeout(resolve,310));
  const capture=async name=>{
    await evaluate('Promise.all(Array.from(document.querySelectorAll(".popup-enter")).flatMap(el=>el.getAnimations()).map(a=>a.finished.catch(()=>{})))');
    await stable();
    await shot(name);
  };
  const wait=(selector,detail=selector)=>until(()=>evaluate('Boolean('+ui(selector)+')'),detail);
  const gone=selector=>until(()=>evaluate('!'+ui(selector)),'close '+selector);
  async function action(selector){
    const enabled=selector+':not(:disabled)';
    await wait(enabled);
    await evaluate('Promise.all(Array.from(document.querySelectorAll(".popup-enter")).flatMap(el=>el.getAnimations()).map(a=>a.finished.catch(()=>{})))');
    await mouseClick(enabled);
  }
  const esc=async()=>{for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27})};
  const select=async ref=>{
    await pressEnter('.worksheet-formula-editing > input:first-child',ref);
    await wait(cell(ref)+'.worksheet-active-cell');
    if(await evaluate('Boolean('+ui(ribbon('删除批注'))+')'))
      await wait(ribbon('删除批注')+'[data-annotation-cell="'+ref+'"]');
    await stable();
  };
  const review=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets[0].review;
  const get=async ref=>(await review()).classicComments.find(note=>note.ref===ref);
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const ready=async()=>{const rev=(await state()).revision;await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(rev))),'review grid revision '+rev);await stable()};
  const type=async text=>{
    await wait(editor+' textarea');
    await evaluate('(()=>{const el='+ui(editor+' textarea')+';el.focus();el.select()})()');
    await call('Input.insertText',{text});
  };
  await resize(1740,1020);
  await openOffice(ribbonFixture,grid);
  await hit('edit review workbook','.document-mode[aria-label="编辑"]');
  await wait('.worksheet-formula-editing');
  await select('C5');
  await action('.document-ribbon [role=tab][aria-label="审阅"]');
  await wait(ribbon('删除批注')+':disabled');
  const original=await review(),initial=(await state()).revision;
  await action(ribbon('重置'));
  await wait(item('重置当前批注')+':disabled');
  await wait(item('重置所有批注')+':not(:disabled)');
  await capture('review-empty-reset');
  await esc();
  await action(ribbon('新建批注'));
  await type('cancel');
  await esc();
  await gone('.sheet-review');
  assert.equal((await state()).revision,initial);
  await action(ribbon('新建批注'));
  await type('Count independently');
  const style=await evaluate('(()=>{const el='+ui(editor)+',c='+ui(cell('C5'))+'.getBoundingClientRect(),r=el.getBoundingClientRect();return [getComputedStyle(el).backgroundColor,el.querySelector("strong.sheet-note-author").innerText,r.x>=c.right-1,r.right<=innerWidth,r.bottom<=innerHeight]})()');
  assert.equal(style[0],'rgb(255, 255, 225)');
  assert.ok(style[1].length>1);
  assert.deepEqual(style.slice(2),[true,true,true]);
  await capture('review-create');
  for(const [type,buttons] of [['mousePressed',1],['mouseReleased',0]])
    await call('Input.dispatchMouseEvent',{type,x:112,y:621,button:'left',buttons,clickCount:1});
  await gone('.sheet-review');
  await until(async()=>(await get('C5'))?.text==='Count independently','outside click commits to C5');
  await ready();
  await select('C5');
  await action(ribbon('编辑批注'));
  await wait(editor+' textarea');
  assert.equal(await evaluate(ui(editor+' textarea')+'.value'),'Count independently');
  await type('Second count');
  await action(editor+' button[type=submit]');
  await wait('.sheet-review-note');
  await esc();
  assert.equal((await get('C5')).text,'Second count');
  await ready();
  for(const [actionName,ref] of [['上一条','B4'],['下一条','C5'],['下一条','B8']]){
    await action(ribbon(actionName));
    await wait(nav+'[data-address="'+ref+'"]');
    await wait(cell(ref)+'.worksheet-active-cell');
    if(ref==='B8'){
      await wait('.sheet-review-message[data-parent]');
      await capture('review-next-thread');
    }
    await esc();
    await gone('.sheet-review');
  }
  for(const ref of ['B4','B8']){
    await checkReviewMarker(evaluate,ui,marker(ref));
  }
  await select('B4');
  await action(ribbon('显示'));
  await capture('review-show');
  await action(item('显示/隐藏批注'));
  await until(async()=>!!(await get('B4')).visible,'pin only the current note');
  await ready();
  await wait(bubble('B4'));
  for(const enabled of [true,false]){
    await action(ribbon('显示'));
    await wait(item('显示所有批注')+'[aria-checked="'+!enabled+'"]');
    await action(item('显示所有批注'));
    await until(async()=>{
      const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
      const [a,b]=content.workbook.sheets.map(s=>s.review);
      return a.classicComments.length===2&&a.classicComments.every(n=>n.visible===enabled)&&
        a.conversations[0].noteLayout?.visible===enabled&&b.classicComments[0].visible===enabled;
    },'persist visibility on both sheets, including the thread box');
    await ready();
    for(const ref of ['B8','B4','C5'])if(enabled)await wait(bubble(ref));else await gone(bubble(ref));
    await capture(enabled?'review-all-on':'review-all-off');
  }
  const moveNote=async ref=>{
    await select(ref);
    await stable();
    const point=await mousePoint(marker(ref));
    const at=async(type,p,button,buttons)=>call('Input.dispatchMouseEvent',{type,...p,button,buttons,clickCount:1});
    await at('mousePressed',point,'right',2);
    await at('mouseReleased',point,'right',0);
    await action(item('调整备注位置与大小'));
    const control=bubble(ref)+'[data-layout] [data-note-handle="move"]';
    await wait(control);
    const start=await mousePoint(control),end={x:start.x+44,y:start.y+24};
    await at('mousePressed',start,'left',1);
    await at('mouseMoved',end,'left',1);
    await wait(bubble(ref)+'[data-dragging]');
    await at('mouseReleased',end,'left',0);
    await until(async()=>(await get(ref)).anchor.from.columnOffset!==15,'move '+ref+' before reset');
    await ready();
  };
  await moveNote('C5');
  await moveNote('B4');
  await action(ribbon('重置'));
  await wait(item('重置当前批注')+':not(:disabled)');
  await capture('review-active-reset');
  await action(item('重置当前批注'));
  await until(async()=>(await get('B4')).anchor?.from?.columnOffset===15,'reset current note');
  await ready();
  assert.notEqual((await get('C5')).anchor.from.columnOffset,15);
  await action(ribbon('重置'));
  await action(item('重置所有批注'));
  await until(async()=>(await get('C5')).anchor?.from?.columnOffset===15,'reset all notes');
  await ready();
  await select('C5');
  await action(ribbon('删除批注'));
  try{
    await until(async()=>!(await get('C5')),'delete only the selected classic note');
  }catch(e){
    await capture('review-delete-diagnostic');
    console.log('After Delete', (await review()).classicComments.map(n=>n.ref),await evaluate('document.querySelector(".worksheet-active-cell")?.dataset.cell'),await state());
    throw e;
  }
  await ready();
  const withoutLayout=threads=>threads.map(({noteLayout,...thread})=>thread);
  assert.deepEqual(withoutLayout((await review()).conversations),withoutLayout(original.conversations));
  await wait(ribbon('删除批注')+':disabled');
  await select('B8');
  await action(ribbon('删除批注'));
  await until(async()=>!(await review()).conversations.length,'delete the conversation with its replies');
  assert.equal((await get('B4')).text,'Original supplier note');
  await ready();
  await capture('review-delete');
  await readable('restore the original workbook reading mode before opening another fixture');
  passed('U-H03','U-H04','U-H05','U-H06','U-H07','U-H08');
}

export const xlsxReviewMarkerFixtures=['xlsx-04-tables-validation-review.xlsx'];
export async function checkXlsxReviewMarker({activeDocument,call,evaluate,host,mouseClick,mousePoint,openOffice,resize,shot,ui,until,passed}){
  const grid='.worksheet-grid:not([hidden])',cell=grid+' td[data-cell="F4"]';
  const marker=cell+' .worksheet-review-marker[data-annotation="thread"]';
  const bubble=grid+' .worksheet-note-bubble:not([hidden])[data-note-cell="F4"]';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  await resize(1620,960);
  await openOffice(xlsxReviewMarkerFixtures[0],grid);
  const initial=await status();
  await until(()=>evaluate('Boolean('+ui(marker)+')'),'F4 threaded comment marker');
  await checkReviewMarker(evaluate,ui,marker);
  assert.match(await evaluate(ui(cell)+'.innerText'),/Synthetic sample/);
  await shot('review-f4-marker');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(marker)});
  await until(()=>evaluate(ui(bubble)+'?.innerText.includes("Check station name against the source list.")'),'F4 source thread hover');
  assert.equal(await evaluate('getComputedStyle('+ui(bubble)+').backgroundColor'),'rgb(255, 255, 225)');
  await shot('review-f4-hover');
  await mouseClick(marker);
  await until(()=>evaluate('document.querySelectorAll(".sheet-review .sheet-review-message").length===2'),'F4 includes the reply');
  assert.match(await evaluate(ui('.sheet-review-thread')+'.innerText'),/Confirmed against field inventory/);
  assert.equal((await status()).revision,initial.revision);
  await evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(el=>el.getAnimations()).map(a=>a.finished.catch(()=>{})))');
  await shot('review-f4-thread');
  passed('U-O07');
}
