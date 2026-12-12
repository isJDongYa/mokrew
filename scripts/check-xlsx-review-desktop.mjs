import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { xlsxReviewFixture } from './check-xlsx-review.mjs';

export const xlsxReviewFixtures = [xlsxReviewFixture];

export async function checkXlsxNoteLayout({activeDocument,call,evaluate,hit,host,mouseClick,mousePoint,openOffice,pressEnter,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const grid = '.worksheet-grid:not([hidden])';
  const name = '.worksheet-formula-editing > input:first-child';
  const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const marker = ref=>cell(ref)+' .worksheet-review-marker';
  const bubble = ref=>grid+' .worksheet-note-bubble:not([hidden])[data-note-cell='+JSON.stringify(ref)+']';
  const selected = '.worksheet-tab[aria-label="Inventory"][aria-selected="true"]';
  const filename = join(project,xlsxReviewFixture);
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
  await openOffice(xlsxReviewFixture,grid);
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
  await reopenSavedOffice(xlsxReviewFixture,grid);
  await wait(bubble('B4'),'the saved native note reopens pinned to its cell');
  assert.deepEqual(await note(),enlarged);
  assert.deepEqual((await review()).conversations,threads);
  assert.deepEqual(await readCells(),scope);
  await mouseClick(marker('B4'));
  await wait('.sheet-review .sheet-review-note','clicking the saved marker still opens the regular review');
  if (savedChecklistSamples) copyFileSync(filename,join(savedChecklistSamples,'xlsx-visual-093-native-note-layout-reopened.xlsx'));
  console.log('XLSX-092 XLSX-093: classic and threaded hover, source and fill hit regions, native note layout, history and saved reopen verified.');
}

export async function checkXlsxReview({ openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit, click,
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
  await hit('open the same legacy note in edit mode', marker('B4'));
  await hit('edit the classic note', within('编辑备注'));
  assert.equal(await evaluate(ui(body + ' textarea') + '.value'), 'Original supplier note');
  await form('Supplier note updated on desktop');
  assert.equal(await evaluate(ui(note + ' strong') + '.textContent'), 'Mira Lee');
  await picture('xlsx-56-native-note-edited');
  await close();

  await select('C4');
  await hit('open the Review ribbon', '.document-ribbon [role=tab][aria-label="审阅"]');
  await hit('add a classic note to the active native cell', '.document-ribbon button[aria-label="新建备注"]:not(:disabled)');
  await form('Check the secondary supplier record');
  await paint('Inventory', 'C4');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Check the secondary supplier record');
  await picture('xlsx-56-native-note-created');
  await close();

  await select('C6');
  await hit('open the Review ribbon', '.document-ribbon [role=tab][aria-label="审阅"]');
  await hit('create a new threaded comment from the ribbon', '.document-ribbon button[aria-label="新建批注"]');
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
  const search = '.sheet-find-dialog[open]';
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
    await hit('search the saved native review entries', search + ' button[aria-label="查找匹配项"]:not(:disabled)');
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
  await toggleMax(false);
  await resize(1280, 900);
  passed('XLSX-R022','XLSX-R054','XLSX-E279','XLSX-E280','XLSX-E281','XLSX-E282','XLSX-E283','XLSX-E284');
}
