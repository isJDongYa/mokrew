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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'pdf-09-page-organization.pdf';
export const pdfPageReorderFixtures = [fixture];

export async function checkPdfPageReorderDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until, valueOf } = context;
  const thumb = page => '.office-nav [data-office-pdf-page="' + page + '"]';
  const stage = page => '.pdf-stage[data-page="' + page + '"]:not([hidden])';
  const canvas = page => stage(page) + ' canvas.pdf-page';
  const organize = '.office-nav button[aria-label="组织页面"]';
  const initial = ['i','ii','DIVIDER','CAL-8','CAL-9','CAL-10'];
  const moved = ['i','DIVIDER','CAL-9','ii','CAL-8','CAL-10'];
  const original = readFileSync(join(project,fixture));
  const preview = async page => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const selected = () => evaluate(`Array.from(document.querySelectorAll('[data-office-pdf-page][aria-pressed="true"]'), node => Number(node.dataset.officePdfPage))`);
  const selectionStatus=()=>evaluate(ui('.pdf-organize-count')+'?.textContent');
  const key=async (name,code,windowsVirtualKeyCode,modifiers=0)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:name,code,windowsVirtualKeyCode,modifiers});
  };
  const order = async () => (await preview(1)).pageLabels.map(item => item.label);
  const waitOrder = (labels, description) => until(async () => JSON.stringify(await order()) === JSON.stringify(labels), description)
    .catch(async error=>{ throw new Error(error.message+' '+JSON.stringify({labels:await order(),cursor:(await status()).cursor,
      selection:await selected(),events:await evaluate('window.pdfThumbEvents')}),{cause:error}); });
  const waitSelected = pages => until(async () => JSON.stringify(await selected()) === JSON.stringify(pages), 'restore the page identities '+pages.join(',')+' in the organizer')
    .catch(async error => { throw new Error(error.message+' '+JSON.stringify({selection:await selected(),events:await evaluate('window.pdfThumbEvents')}),{cause:error}); });
  const choose = async (page, modifier = '') => {
    await until(()=>evaluate('Boolean('+ui(thumb(page))+')'),'mount thumbnail '+page);
    await evaluate(`${ui(thumb(page))}.dispatchEvent(new MouseEvent('click',{bubbles:true,shiftKey:${modifier==='shift'},metaKey:${modifier==='meta'}}))`);
  };
  async function rowPoint(page, fraction, scroll = true) {
    if (scroll) await evaluate(`(() => {
      const nav=${ui('.office-nav')}, row=${ui(thumb(page))};
      const rect=row.getBoundingClientRect();
      nav.scrollTop+=rect.top-nav.getBoundingClientRect().top+(rect.height-nav.clientHeight)/2;
      return new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))));
    })()`);
    return until(() => evaluate(`(() => {
      const row=${ui(thumb(page))};
      if (!row || (${scroll} && !row.querySelector('canvas'))) return;
      const b=row.getBoundingClientRect(), x=b.left+b.width*.55;
      // The sticky navigation strip can cover the top of the preceding row.
      // Probe only the same insertion half, without scrolling the drag origin.
      const requested=${fraction};
      for (const offset of requested<.5 ? [requested,.36,.44] : [requested]) {
        const y=b.top+b.height*offset;
        if (row.contains(document.elementFromPoint(x,y))) return {x,y};
      }
    })()`), 'reach the visible portion of thumbnail ' + page).catch(async error=>{
      await shot('pdf-page-organizer-failure');
      const state=await evaluate(`(() => {
        const nav=${ui('.office-nav')}, row=${ui(thumb(page))};
        return {scroll:[nav.scrollTop,nav.scrollHeight,nav.clientHeight],row:row?.getBoundingClientRect().toJSON(),
          nav:nav.getBoundingClientRect().toJSON(),edge:document.querySelector('[data-pdf-drop-edge]')?.dataset.officePdfPage};
      })()`);
      throw new Error(error.message+' '+JSON.stringify(state),{cause:error});
    });
  }
  async function startDrag(page, dropOnLastPage) {
    const start = await rowPoint(page,.5);
    const scroll = await evaluate(ui('.office-nav') + '.scrollTop');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
    const edge = await evaluate(`(() => { const b=${ui('.office-nav')}.getBoundingClientRect(); return {x:${start.x},y:b.bottom-4}; })()`);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...edge,button:'left',buttons:1});
    await until(() => evaluate(ui('.office-nav') + `.scrollTop > ${scroll+30}`), 'thumbnail drag autoscrolls towards later pages')
      .catch(async error=>{
        await shot('pdf-page-drag-scroll-start');
        const bounds=await evaluate(`(()=>{
          const nav=${ui('.office-nav')};
          return {top:nav.scrollTop,limit:nav.scrollHeight-nav.clientHeight,height:nav.clientHeight,
            drop:document.querySelector('[data-pdf-drop-edge]')?.dataset.officePdfPage,events:window.pdfThumbEvents.slice(-6)};
        })()`);
        throw new Error(error.message+' '+JSON.stringify({page,start,edge,scroll,bounds}),{cause:error});
      });
    if (!dropOnLastPage) return edge;
    await until(()=>evaluate(`(() => {
      const nav=${ui('.office-nav')},row=${ui(thumb(6))};
      return row && row.getBoundingClientRect().bottom<=nav.getBoundingClientRect().bottom+1;
    })()`),'hold at the edge until the final thumbnail is wholly visible',60000).catch(async error=>{
      await shot('pdf-page-drag-scroll-limit');
      console.error(JSON.stringify(await evaluate(`(()=>{
        const nav=${ui('.office-nav')},row=${ui(thumb(6))};
        return {top:nav.scrollTop,limit:nav.scrollHeight-nav.clientHeight,bounds:nav.getBoundingClientRect().toJSON(),
          row:row.getBoundingClientRect().toJSON()};
      })()`)));
      throw error;
    });
    const end = await rowPoint(6,.28,false);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
    await until(() => evaluate(ui(thumb(6)) + '?.dataset.pdfDropEdge === "before" && '+ui(thumb(6))+ '?.dataset.pdfDropLabel === "2 页"'),
      'show the insertion line and exact count before the final page');
    return end;
  }

  await resize(1510,875);
  await openOffice(fixture,canvas(1));
  await hit('open reading thumbnails','.document-reading-controls button[aria-label="缩略图"]');
  await choose(2);
  await until(() => evaluate(`${ui(thumb(2))}?.getAttribute('aria-current') === 'page' && !${ui(thumb(2))}?.hasAttribute('aria-pressed')`),
    'the reader thumbnail opens page ii');
  await hit('start editing','button.document-mode[aria-label="编辑"]');
  await hit('organize the copied PDF',organize);
  await evaluate(`window.pdfThumbEvents=[]; for (const type of ['pointerdown','pointerup','click'])
    document.addEventListener(type,event=>window.pdfThumbEvents.push([type,event.target.closest?.('[data-office-pdf-page]')?.dataset.officePdfPage,event.shiftKey,event.metaKey]),true);`);
  await choose(2);
  await waitSelected([2]);
  await choose(4,'shift');
  await waitSelected([2,3,4]);
  await choose(3,'meta');
  await waitSelected([2,4]);
  assert.match(await selectionStatus(),/^2 页已选/u);
  assert.equal(await evaluate(ui(thumb(2))+'?.getAttribute("aria-current")'),'page');
  assert.notEqual(await evaluate(ui(thumb(2))+' && getComputedStyle('+ui(thumb(2))+').boxShadow'),
    await evaluate(ui(thumb(4))+' && getComputedStyle('+ui(thumb(4))+').boxShadow'));
  await evaluate(ui(thumb(2))+'.focus({preventScroll:true})');
  await key('a','KeyA',65,process.platform==='darwin'?4:2);
  await waitSelected([1,2,3,4,5,6]);
  assert.match(await selectionStatus(),/^6 页已选.*至少保留一页/u);
  assert.equal(await evaluate(ui('.pdf-organize-actions button[aria-label="删除选中页"]')+'.disabled'),true);
  await choose(2);
  await choose(4,'meta');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Backspace',code:'Backspace',windowsVirtualKeyCode:8});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Backspace',code:'Backspace',windowsVirtualKeyCode:8});
  await until(()=>evaluate('Boolean('+ui('[role=menuitem][aria-label="删除 2 个选中页"]')+')'),'Delete is scoped to the selected thumbnails and asks first');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui('[role=menuitem][aria-label="删除 2 个选中页"]')),'dismiss the page deletion without changes');

  // On compact displays the whole six-page list can fit within 19 DIP
  // of the bottom. Use the real divider to expose a meaningful drag range.
  const scrollRange=()=>evaluate(`${ui('.office-nav')}.scrollHeight-${ui('.office-nav')}.clientHeight`);
  if (await scrollRange()<64) {
    await evaluate(ui('.pdf-navigation-grip:not([hidden])')+'.focus({preventScroll:true})');
    for(let i=0;i<3;i++) await key('ArrowRight','ArrowRight',39);
    await until(async()=>await scrollRange()>=64,'provide enough thumbnail overflow to exercise edge scrolling');
  }
  console.log('thumbnail scroll range',await scrollRange());
  let end = await startDrag(2,false);
  const invalid = {x:await evaluate(ui('.office-nav')+'.getBoundingClientRect().right+72'),y:end.y};
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...invalid,button:'left',buttons:1});
  await until(()=>evaluate(ui('.pdf-page-drop-blocked')+'?.textContent==="无法移至此处" && !document.querySelector("[data-pdf-drop-edge]")'),
    'leaving the thumbnail rail replaces the blue insertion line with an unavailable hint');
  await shot('pdf-page-outside-thumbnail-drop');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...invalid,button:'left',clickCount:1});
  await until(()=>evaluate('!'+ui('.pdf-page-drop-blocked')),'clear the unavailable hint after an invalid release');
  await waitOrder(initial,'a prohibited release leaves page order intact');
  assert.equal((await status()).cursor,0);
  end = await startDrag(2,false);
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  assert.equal(await evaluate('Boolean('+ui('[data-pdf-drop-edge]')+')'),false);
  assert.equal((await status()).cursor,0);
  await waitOrder(initial,'Escape leaves the original page order');
  await waitSelected([2,4]);

  // startDrag compares against the actual scroll position after the start
  // row was brought back into view. Both drags can reach the same limit.
  end = await startDrag(2,true);
  await shot('pdf-page-insertion-line');
  assert.equal(await evaluate(ui(thumb(6))+'?.dataset.pdfDropEdge'),'before');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  await waitOrder(moved,'coalesce the nonadjacent pages in their original relative order');
  await waitSelected([4,5]);
  assert.deepEqual((await preview(4)).outline.map(item => [item.title,item.pageNumber]),[['Calibration bookmark',5]]);
  assert.equal((await preview(4)).pages[0].annotations[0].destination.pageNumber,5);
  await hit('undo page reordering','.office-quick-actions button[aria-label="撤销"]:enabled');
  await waitOrder(initial,'undo the reorder');
  await waitSelected([2,4]);
  await until(() => evaluate(ui(thumb(2)) + '?.getAttribute("aria-current") === "page"'), 'restore the prior active page');
  await hit('redo page reordering','.office-quick-actions button[aria-label="重做"]:enabled');
  await waitOrder(moved,'redo the reorder');
  await waitSelected([4,5]);
  const contiguous=await rowPoint(4,.5);
  const earlier=await rowPoint(3,.24,false);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...contiguous,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...earlier,button:'left',buttons:1});
  await until(()=>evaluate(ui(thumb(3))+'?.dataset.pdfDropEdge === "before"'),'preview a contiguous block moving toward earlier pages');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...earlier,button:'left',clickCount:1});
  await waitOrder(['i','DIVIDER','ii','CAL-8','CAL-9','CAL-10'],'move the adjacent thumbnails in their existing order');
  await waitSelected([3,4]);
  await hit('restore the chosen saved page arrangement','.office-quick-actions button[aria-label="撤销"]:enabled');
  await waitOrder(moved,'undo the contiguous move before saving the first layout');
  await waitSelected([4,5]);
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-page-order-reopened.pdf'));
  await reopenSavedOffice(fixture,'canvas.pdf-page');
  await waitOrder(moved,'reopen the actual saved page tree');
  await valueOf('.document-reading-controls input[aria-label="页码"]','4');
  await valueOf('.document-reading-controls input[data-zoom]','160');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.includes("4 / 6 · ii")'), 'remember the exact origin of the relocated link');
  const linkOrigin=await evaluate(`[${ui('.pdf-page-status')}.textContent,${ui('.pdf-zoom-status')}.textContent]`);
  await hit('follow the moved page link',stage(4)+' .pdf-internal-link[aria-label$="5"]');
  await until(() => evaluate(ui(stage(5)+' .pdf-text')+'?.textContent.includes("Calibration")'), 'read the original destination of the moved link');
  assert.equal((await preview(5)).outline[0].pageNumber,5);
  const settleZoom=()=>evaluate(`new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true)))))`);
  const shape=()=>evaluate(`(()=>{
    const view=${ui('.pdf-document')},paper=${ui(stage(5))};
    return {viewport:[view.clientWidth,view.clientHeight,view.scrollWidth,view.scrollHeight],pane:paper.getBoundingClientRect().toJSON(),
      zoom:${ui('.pdf-zoom-status')}?.textContent,scroll:[view.scrollLeft,view.scrollTop]};
  })()`);
  await settleZoom();
  const followed=await shape();
  console.log('follow',JSON.stringify(followed));
  const linkDestination=await evaluate(`[${ui('.pdf-page-status')}.textContent,${ui('.pdf-zoom-status')}.textContent]`);
  await hit('go back from the actual link destination','button[aria-label="返回上一位置"]:enabled');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.includes("4 / 6 · ii")'), 'restore the physical link origin and its logical page');
  assert.deepEqual(await evaluate(`[${ui('.pdf-page-status')}.textContent,${ui('.pdf-zoom-status')}.textContent]`),linkOrigin);
  await hit('go forward again to the actual link destination','button[aria-label="前往下一位置"]:enabled');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.includes("5 / 6 · CAL-8")'), 'restore the exact physical destination and its label');
  await settleZoom();
  const forwarded=await shape();
  console.log('forward',JSON.stringify(forwarded));
  assert.deepEqual(forwarded.viewport,followed.viewport);
  for (const key of ['x','y','width','height']) assert.ok(Math.abs(forwarded.pane[key]-followed.pane[key])<=1,key);
  assert.deepEqual(await evaluate(`[${ui('.pdf-page-status')}.textContent,${ui('.pdf-zoom-status')}.textContent]`),linkDestination);
  await valueOf('.document-reading-controls input[aria-label="页码"]','1');
  await hit('open the bookmark tree after restarting the reader','.document-reading-controls button[aria-label="书签"]');
  await hit('open the moved bookmark destination','[role=menuitem][aria-label="Calibration bookmark"]');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.includes("5 / 6 · CAL-8")'), 'the original bookmark still resolves to the relocated page');
  await shot('pdf-page-order-reopened');

  await hit('return to the page organization workbench','button.document-mode[aria-label="编辑"]');
  if (await evaluate('!'+ui(organize+'[aria-pressed="true"]'))) await hit('organize the reordered pages',organize);
  await choose(2);
  await choose(5,'meta');
  await waitSelected([2,5]);
  await evaluate(ui(thumb(2))+'.focus({preventScroll:true})');
  await key('Backspace','Backspace',8);
  const deleteSummary=await until(()=>evaluate(ui('.pdf-delete-pages-summary')+'?.textContent'),'show the exact page deletion summary');
  assert.match(deleteSummary,/2 · DIVIDER.*5 · CAL-8/u);
  assert.match(deleteSummary,/受影响的链接 1 · 4 · ii → 5 · CAL-8/u);
  await shot('pdf-page-deletion-shows-labels-and-incoming-links');
  await hit('submit the linked page deletion to the native page tree','[role=menuitem][aria-label="删除 2 个选中页"]');
  await until(()=>evaluate('document.body.innerText.includes("references outside its Page Tree parent")'),
    'report why the referenced page cannot safely be detached');
  assert.deepEqual(await order(),moved);
  assert.equal((await status()).cursor,0);

  await choose(2);
  await choose(6,'meta');
  await waitSelected([2,6]);
  await evaluate(ui(thumb(2))+'.focus({preventScroll:true})');
  await key('Backspace','Backspace',8);
  await hit('confirm precisely two pages without surviving links','[role=menuitem][aria-label="删除 2 个选中页"]');
  const retained=['i','CAL-9','ii','CAL-8'];
  await waitOrder(retained,'delete only the confirmed pair');
  await waitSelected([2]);
  await until(()=>evaluate(ui(thumb(2))+'?.getAttribute("aria-current")==="page"'),'activate the adjacent retained page');
  assert.equal((await preview(3)).pages[0].annotations[0].destination.pageNumber,4);
  await hit('undo deleting the two pages','.office-quick-actions button[aria-label="撤销"]:enabled');
  await waitOrder(moved,'undo precisely the confirmed page deletion');
  await waitSelected([2,6]);
  await hit('redo deleting the two pages','.office-quick-actions button[aria-label="重做"]:enabled');
  await waitOrder(retained,'redo precisely the confirmed page deletion');
  await hit('leave page organization at the resulting page',organize);
  await until(()=>evaluate(ui(thumb(2))+'?.getAttribute("aria-current")==="page" && !'+ui(thumb(2))+'?.hasAttribute("aria-pressed")'),
    'navigation returns to a single active page');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-confirmed-page-deletion-reopened.pdf'));
  await reopenSavedOffice(fixture,'canvas.pdf-page');
  await waitOrder(retained,'reopen the actual saved result of deleting the selected pages');
  await shot('pdf-confirmed-page-deletion-reopened');
  console.log('Verified thumbnail range selection, edge scroll, cancel, reordering, precise deletion and saved destinations.');
}
