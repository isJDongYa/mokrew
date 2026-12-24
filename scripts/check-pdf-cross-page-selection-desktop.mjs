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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'pdf-01-operations-report.pdf';
const viewport = '.pdf-document';
export const pdfCrossPageSelectionFixtures = [fixture];
const readerFonts='pdf-06-vector-color-and-fonts.pdf';
const sourceVertical='pdf-60-native-cid-vertical-and-cff-fonts.pdf';
export const pdfReaderGlyphFixtures=[readerFonts,sourceVertical];

export async function checkPdfReaderGlyphsDesktop({ activeDocument, call, evaluate, hit, host, openOffice,
  project, resize, shot, toggleMax, ui, until, valueOf }) {
  const reader='.document-reading-controls';
  const stage=number=>'.pdf-stage[data-page="'+number+'"]:not([hidden])';
  const canvas=number=>stage(number)+' canvas.pdf-page';
  const select=()=>evaluate('getSelection().toString()');
  const file=join(project,readerFonts);
  const original=readFileSync(file);
  async function wordPoint(needle, offset, length=1) {
    return until(()=>evaluate(`(() => {
      const span=[...document.querySelectorAll(${JSON.stringify(stage(2)+' .pdf-text span')})]
        .find(item=>item.textContent.includes(${JSON.stringify(needle)}));
      if (!span?.firstChild) return;
      const start=span.textContent.indexOf(${JSON.stringify(needle)})+${offset};
      const range=document.createRange();
      range.setStart(span.firstChild,start);range.setEnd(span.firstChild,start+${length});
      const bounds=range.getBoundingClientRect(),x=(bounds.left+bounds.right)/2,y=(bounds.top+bounds.bottom)/2;
      if (span.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'hit a real glyph in '+needle).catch(async error=>{
      await shot('pdf-reader-glyph-hit-diagnostic');
      const state=await evaluate(`({page:${ui('.pdf-page-status')}?.textContent,
        runs:[...document.querySelectorAll(${JSON.stringify(stage(2)+' .pdf-text span')})]
          .map(span=>({text:span.textContent,rect:span.getBoundingClientRect().toJSON()}))})`);
      throw new Error(error.message+' · '+JSON.stringify(state),{cause:error});
    });
  }
  const left=(type,point,count)=>call('Input.dispatchMouseEvent',{
    type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:count,
  });
  async function doubleClick(at,release=true) {
    await left('mousePressed',at,1);
    await left('mouseReleased',at,1);
    await left('mousePressed',at,2);
    if (release) await left('mouseReleased',at,2);
  }
  await resize(1610,985);
  await openOffice(readerFonts,canvas(1));
  await hit('show only the requested physical sheet',reader+' button[aria-label="单页查看"]');
  await valueOf(reader+' input[aria-label="页码"]','2');
  await hit('fit the native Unicode sample',reader+' button[aria-label="适应整页"]');
  await doubleClick(await wordPoint('中文字体与复制',0),false);
  await until(async()=> await select()==='中文','select the native Han word by character cluster');
  const across=await wordPoint('复制',0);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...across,buttons:1});
  await left('mouseReleased',across,2);
  await until(async()=> await select()==='中文字体与复制','expand the native Han selection by words');
  await doubleClick(await wordPoint('Á',0,2));
  await until(async()=> await select()==='Á','retain a base letter and its combining mark as one word');
  await doubleClick(await wordPoint('café',1));
  await until(async()=> await select()==='café','select the authored accented Latin word');
  await hit('rotate the real PDF viewport a quarter turn',reader+' button[aria-label="顺时针旋转视图"]');
  const angled=await wordPoint('Rotated text',2);
  const first=await wordPoint('Rotated text',0), last=await wordPoint('Rotated text',11);
  assert.ok(Math.abs(last.y-first.y)>20 && Math.abs(last.x-first.x)>6,{first,last});
  await doubleClick(angled,false);
  await until(async()=> await select()==='Rotated','hit the tilted source glyph on the rotated canvas');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...last,buttons:1});
  await left('mouseReleased',last,2);
  await until(async()=> await select()==='Rotated text','expand along the oblique baseline after the view rotation');
  await shot('pdf-reading-angled-glyphs-after-view-rotation');
  const corners=[{x:first.x,y:last.y},{x:last.x,y:first.y}];
  const empty=await evaluate(`(${JSON.stringify(corners)}).find(({x,y})=>document.elementFromPoint(x,y)?.matches('.pdf-text'))`);
  assert.ok(empty,'locate an empty corner of the tilted run’s bounding box on the page');
  await doubleClick(empty);
  await until(async()=> await select()==='','a corner of the diagonal bounding box does not select the angled line');
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
  assert.deepEqual(readFileSync(file),original);
  await toggleMax(false);

  await openOffice(sourceVertical,canvas(1));
  await hit('fit the actual native writing-mode atlas',reader+' button[aria-label="适应整页"]');
  const prior=readFileSync(join(project,sourceVertical));
  const verticalPoint=(left,up)=>until(()=>evaluate(`(() => {
    const paper=${ui(canvas(1))};
    if (!paper) return;
    const b=paper.getBoundingClientRect();
    const x=b.left+b.width*${left}/535,y=b.top+b.height*(335-${up})/335;
    if(paper.closest('.pdf-stage').contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'project the first actual glyph in the vertical font fixture');
  const firstVertical=await verticalPoint(278,254);
  const nextVertical=await verticalPoint(278,205);
  await doubleClick(firstVertical,false);
  await until(async()=> await select()==='Ω','select the first vertical glyph rather than its neighboring column');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...nextVertical,buttons:1});
  await left('mouseReleased',nextVertical,2);
  await until(async()=> await select()==='Ω字','extend along the vertical native glyph sequence');
  const exact=await until(()=>evaluate(`[...document.querySelectorAll('.pdf-vertical-selection polygon')]
    .map(polygon=>polygon.getAttribute('points').split(' ').map(pair=>pair.split(',').map(Number)))`).then(points=>points.length===2 && points),
    'paint each selected glyph quadrilateral instead of a column-wide rectangle');
  const min=(quad,axis)=>Math.min(...quad.map(point=>point[axis]));
  assert.ok(Math.abs(min(exact[0],0)-260)<.01 && Math.abs(min(exact[1],0)-259)<.01,JSON.stringify(exact));
  assert.ok(min(exact[1],1)>min(exact[0],1)+40,JSON.stringify(exact));
  await shot('pdf-reading-native-vertical-case');
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
  assert.deepEqual(readFileSync(join(project,sourceVertical)),prior);
}

export async function checkPdfCrossPageSelectionDesktop({ call, evaluate, hit, host, activeDocument, openOffice,
  project, resize, shot, ui, until, valueOf, saveDocument, reopenSavedOffice,visualWidth }) {
  const source = join(project, fixture);
  const original = readFileSync(source);
  const canvas = number => `.pdf-stage[data-page="${number}"] canvas.pdf-page`;
  const scroll = () => evaluate(ui(viewport) + '.scrollTop');
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const selection = () => evaluate(`(() => {
    const selected = window.getSelection();
    const page = node => node?.parentElement?.closest('.pdf-stage')?.dataset.page;
    return { from: Number(page(selected.anchorNode)), to: Number(page(selected.focusNode)), text: selected.toString() };
  })()`);
  const position = number => evaluate(`(() => {
    const view = ${ui(viewport)}.getBoundingClientRect();
    const targets=Array.from(document.querySelectorAll('.pdf-stage[data-page="${number}"] .pdf-text span'));
    targets.sort((a,b)=>Number(b.textContent.startsWith('Record NB'))-Number(a.textContent.startsWith('Record NB')));
    for (const target of targets) {
      const box = target.getBoundingClientRect();
      const x = box.left + Math.min(10, box.width / 2), y = (box.top + box.bottom) / 2;
      if (box.width && x > view.left + 10 && x < view.right - 25 && y > view.top + 28 && y < view.bottom - 28
        && target.contains(document.elementFromPoint(x,y))) return {x,y};
    }
  })()`);
  const input = (type, point) => call('Input.dispatchMouseEvent', type === 'mouseMoved'
    ? { type, ...point, button:'left',buttons:1 }
    : { type, ...point, button:'left', buttons: type === 'mousePressed' ? 1 : 0, clickCount:1 });
  const near = (point, side) => evaluate(`({
    x:${point.x}, y:${ui(viewport)}.getBoundingClientRect().${side} ${side==='bottom' ? '- 12' : '+ 12'},
  })`);
  const pressEsc = async () => {
    const event = { key:'Escape', code:'Escape', windowsVirtualKeyCode:27 };
    await call('Input.dispatchKeyEvent', { type:'keyDown', ...event });
    await call('Input.dispatchKeyEvent', { type:'keyUp', ...event });
  };
  const waitFrame = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');

  await resize(1280, 870);
  await openOffice(fixture, canvas(1));
  await hit('select continuous PDF reading', '.document-reading-controls button[aria-label="连续查看"]');
  if(visualWidth){
    // Keep a single sheet taller than the view so reaching the next page
    // requires native edge auto-scroll even with a compact inspector.
    await valueOf('.document-reading-controls input[data-zoom]','120');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="120%"'),'zoom for edge selection');
    await waitFrame();
    await evaluate(ui(viewport)+'.scrollTo({left:0,top:0,behavior:"instant"})');
    await waitFrame();
    await shot('pdf-actual-reading-edge-start');
  }
  const before = await status();
  const from = await until(() => position(1), 'find visible native text on page one');
  const start = await scroll();
  const bottom = await near(from, 'bottom');
  await evaluate(`(()=>{
    window.pdfEdgeHistory=[];
    window.addEventListener('blur',()=>window.pdfEdgeHistory.push(['blur',document.visibilityState]),{once:true});
    const viewport=${ui(viewport)};
    for(const t of ['pointerdown','pointermove','pointercancel','gotpointercapture','lostpointercapture']){
      document.addEventListener(t,e=>{
        if(window.pdfEdgeHistory.length<16)window.pdfEdgeHistory.push([e.type,e.clientX,e.clientY,e.buttons,
          e.target.tagName,e.target.className,viewport.contains(e.target),viewport.hasPointerCapture(e.pointerId),viewport.scrollTop]);
      },{capture:true});
    }
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...from});
  await input('mousePressed', from);
  await input('mouseMoved', {...from,y:from.y+12});
  await waitFrame();
  await input('mouseMoved', bottom);
  const forward = await until(async () => {
    const selected = await selection();
    return selected.from === 1 && selected.to >= 2 && selected.text.trim().length > 50 && selected;
  }, 'edge autoscroll extends the native text selection across PDF pages',60000).catch(async error=>{
    await shot('pdf-forward-edge-diagnostic');
    console.log('edge events',JSON.stringify(await evaluate('window.pdfEdgeHistory')));
    console.log('forward',JSON.stringify({from,start,bottom,after:await scroll(),selected:await selection()}).slice(0,500));
    throw error;
  });
  await input('mouseReleased', bottom);
  const stopped = await scroll();
  assert.ok(stopped > start + 50);
  await waitFrame();
  assert.equal(await scroll(), stopped, 'pointer release stops edge autoscroll');
  await shot('pdf-reading-cross-page-selection');
  const copied = await evaluate(`(() => {
    const data = new DataTransfer();
    document.dispatchEvent(new ClipboardEvent('copy', { bubbles:true, cancelable:true, clipboardData:data }));
    return data.getData('text/plain');
  })()`);
  assert.ok(copied.length > 40 && copied.includes('\n'));
  assert.ok(!/\n{3}/u.test(copied), 'a page gap contributes no selection text');

  await call('Input.dispatchMouseEvent', { type:'mouseWheel', x:bottom.x, y:bottom.y - 35, deltaX:0, deltaY:160 });
  const backward = await until(() => position(forward.to), 'find a visible text anchor on the next page');
  const top = await near(backward, 'top');
  await input('mousePressed', backward);
  await input('mouseMoved',{...backward,y:backward.y-12});
  await waitFrame();
  await input('mouseMoved', top);
  await until(async () => {
    const selected = await selection();
    return selected.from === forward.to && selected.to < forward.to && selected.text.trim().length > 25;
  }, 'reverse pointer glide extends a PDF selection toward the earlier page',60000);
  await pressEsc();
  await input('mouseReleased', top);
  const cancelled = await scroll();
  await waitFrame();
  assert.equal(await scroll(), cancelled);

  await valueOf('.document-reading-controls input[aria-label="页码"]','1');
  const wordPoint = offset=>until(()=>evaluate(`(() => {
    const run=[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span')].find(item=>item.textContent.startsWith('Record NB-001 belongs'));
    if (!run?.firstChild) return;
    run.scrollIntoView({block:'nearest',inline:'nearest'});
    const range=document.createRange();range.setStart(run.firstChild,${offset});range.setEnd(run.firstChild,${offset+1});
    const b=range.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    if (run.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'reach a text glyph for word selection');
  const pickWord = await wordPoint(2);
  await input('mousePressed',pickWord);
  await input('mouseReleased',pickWord);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...pickWord,button:'left',buttons:1,clickCount:2});
  await until(async()=> (await selection()).text==='Record','double click applies an exact PDF word boundary');
  const expand = await wordPoint(17);
  await input('mouseMoved',expand);
  await until(async()=> (await selection()).text==='Record NB-001 belongs','holding the second click extends by whole words');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...expand,button:'left',clickCount:2});
  await shot('pdf-reader-word-selection');
  assert.equal((await status()).cursor, before.cursor);
  assert.deepEqual(readFileSync(source), original);

  const tools='.pdf-reading-selection-tools';
  await until(()=>evaluate('Boolean('+ui(tools)+')'),'show the selection tools once on pointer release');
  assert.equal(await evaluate(`Boolean(${ui(tools)}?.contains(document.activeElement))`),false);
  const fly=await evaluate(`(() => {
    const b=${ui(tools)}.getBoundingClientRect(),v=${ui(viewport)}.getBoundingClientRect();
    const [r]=getSelection().getRangeAt(0).getClientRects();
    return {point:{x:b.x+b.width/2,y:b.y+b.height/2},bottom:b.bottom,top:b.top,left:b.left,right:b.right,
      contents:r.toJSON(),view:v.toJSON()};})()`);
  assert.ok(fly.left>=fly.view.left && fly.right<=fly.view.right && fly.top>=fly.view.top && fly.bottom<=fly.view.bottom);
  assert.ok(fly.bottom<=fly.contents.top || fly.top>=fly.contents.bottom || fly.right<=fly.contents.left || fly.left>=fly.contents.right);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...fly.point});
  await until(()=>evaluate(ui(tools)+'?.matches(":hover")'),'keep the mini toolbar visible when the pointer crosses into it');
  assert.equal((await selection()).text,'Record NB-001 belongs');
  assert.equal(await evaluate(`Boolean(${ui(tools)}?.contains(document.activeElement))`),false);
  await shot('pdf-reader-floating-toolbar-pointer-and-uncovered-range');
  await evaluate(`window.pdfCopiedText=''; navigator.clipboard.writeText=async value=>{window.pdfCopiedText=value}`);
  await hit('copy the exact displayed PDF selection',tools+' button[aria-label="复制所选文字"]');
  await until(()=>evaluate('window.pdfCopiedText==="Record NB-001 belongs"'),'hand exactly the original reading-order text to the clipboard');
  const repeatWord=await wordPoint(2), repeatEnd=await wordPoint(17);
  await input('mousePressed',repeatWord);
  await input('mouseReleased',repeatWord);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...repeatWord,button:'left',buttons:1,clickCount:2});
  await until(async()=> (await selection()).text==='Record','select the same whole word with the next completed gesture');
  await input('mouseMoved',repeatEnd);
  await until(async()=> (await selection()).text==='Record NB-001 belongs','extend the second word selection');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...repeatEnd,button:'left',clickCount:2});
  await until(()=>evaluate('Boolean('+ui(tools)+')'),'show the toolbar again on the next completed selection');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:fly.view.right-14,y:fly.view.bottom-12});
  assert.equal(await evaluate('Boolean('+ui(tools)+')'),true);
  await until(()=>evaluate('!'+ui(tools)),'retire the mini toolbar after pointer departure without clearing the selected text');
  assert.equal((await selection()).text,'Record NB-001 belongs');
  const contextAt=await wordPoint(3);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...contextAt,button:'right',buttons:2,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...contextAt,button:'right',clickCount:1});
  const contextCopy='.menu [role=menuitem][aria-label="复制所选文字"]';
  await until(()=>evaluate('Boolean('+ui(contextCopy)+')'),'open the PDF text context menu at the existing selection');
  assert.equal((await selection()).text,'Record NB-001 belongs');
  await pressEsc();
  await until(()=>evaluate('!'+ui(contextCopy)),'dismiss the contextual menu with Escape');
  const startWord=await wordPoint(2);
  const lastWord=await wordPoint(17);
  await input('mousePressed',startWord);
  await input('mouseMoved',lastWord);
  await input('mouseReleased',lastWord);
  await hit('create a true PDF annotation from the reader',tools+' button[aria-label="高亮所选文字"]');
  const markup=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].annotations
    .filter(item=>item.subtype==='Highlight');
  await until(async()=> (await markup()).length===1,'transition into editing and write the actual annotation');
  assert.equal(await evaluate('Boolean('+ui(tools)+')'),false);
  await saveDocument();
  await reopenSavedOffice(fixture,canvas(1));
  assert.equal((await markup()).length,1);
  for (const [kind,label] of [['Underline','给所选文字加下划线'],['StrikeOut','给所选文字加删除线'],['Squiggly','给所选文字加波浪线']]) {
    await until(()=>evaluate('Boolean('+ui('.document-reading-controls:not([hidden]) input[aria-label="页码"]')+')'),'finish switching to the reopened reader before selecting '+kind);
    await waitFrame();
    const start=await wordPoint(2), end=await wordPoint(17);
    await input('mousePressed',start);
    await input('mouseMoved',end);
    assert.equal(await evaluate('Boolean('+ui(tools)+')'),false);
    await input('mouseReleased',end);
    await hit('create the exact PDF annotation directly from the reader '+kind,tools+' button[aria-label='+JSON.stringify(label)+']').catch(async error=>{
      await shot('pdf-reading-selection-failure-'+kind);
      throw new Error(error.message+' '+JSON.stringify({selection:await selection(),mode:(await status()).mode,at:await evaluate('document.elementFromPoint('+start.x+','+start.y+')?.outerHTML.slice(0,125)')}));
    });
    await until(async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0]
      .annotations.some(item=>item.subtype===kind && item.quadPoints?.length),'save the selected reader menu action as '+kind);
    assert.equal(await evaluate('Boolean('+ui(tools)+')'),false);
    await hit('return to the same reading page','button.document-mode[aria-label="只读"]');
  }
  await saveDocument();
  await reopenSavedOffice(fixture,canvas(1));
  const persisted=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].annotations;
  for (const kind of ['Highlight','Underline','StrikeOut','Squiggly']) assert.ok(persisted.some(item=>item.subtype===kind && item.quadPoints?.length));
  await shot('pdf-reader-text-markups-reopened');
  console.log('Verified native reading order, double-click words, cross-page ranges, contextual copy and the saved reader text markups.');
}
