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
import { basename, join } from 'node:path';

const comments='pdf-18-annotation-review-and-measurement.pdf';
const dates='arlington-reference-next/pdfium-linearized-circle-annotation.pdf';
export const pdfReviewWorkflowFixtures=[comments,dates];

export async function checkPdfReviewWorkflowDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf}) {
  const panel='.pdf-review-list';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const entry=label=>'[role="menuitem"][aria-label='+JSON.stringify(label)+']';
  const page=number=>`.pdf-stage[data-page="${number}"]:not([hidden])`;
  const canvas=number=>page(number)+' canvas.pdf-page';
  const row=id=>panel+' [data-pdf-review-annotation='+JSON.stringify(id)+']';
  const menu=id=>panel+' [data-pdf-review-more='+JSON.stringify(id)+']';
  const draft='dialog.pdf-review-reply[open]';
  const input=draft+' textarea';
  const originals=readFileSync(join(project,comments));
  const preview=async options=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),...options})).content;
  const revision=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const status=()=>evaluate(ui('.pdf-page-status')+'?.textContent');
  const annotations=async()=> (await preview({page:1})).annotationIndex;
  const menuAction=async(id,label)=>{
    await hit('open the action menu for the specific real annotation',menu(id));
    await hit(label,entry(label)+':enabled');
  };
  const listOrder=()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(panel+' .pdf-review-row')}),e=>e.dataset.pdfReviewAnnotation)`);
  const key=async(name,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:name,code:name,windowsVirtualKeyCode});
  };
  async function showList() {
    await hit('enter the editor for the review workbench',button('编辑')+'.document-mode');
    await hit('show the PDF comment controls','.document-ribbon [role=tab][aria-label="批注"]');
    await hit('show the actual document review panel','.document-ribbon '+button('批注列表'));
  }
  await resize(1500,950);
  await openOffice(comments,canvas(1));
  await showList();
  const items=await annotations();
  const first=items.find(item=>item.contents==='Check gate clearance');
  const second=items.find(item=>item.contents==='Review lift clearance');
  const before=(await preview({view:'text'})).pages;
  assert.deepEqual(await listOrder(),items.map(item=>item.id));
  await valueOf(panel+' select[aria-label="批注排序"]','author');
  const authors=items.toSorted((left,right)=>left.title.localeCompare(right.title)||left.pageNumber-right.pageNumber);
  assert.deepEqual(await listOrder(),authors.map(item=>item.id));
  await valueOf(panel+' select[aria-label="筛选作者"]','Ada');
  await until(async()=>JSON.stringify(await listOrder())===JSON.stringify([first.id,second.id]),'scope the actual two-page index to its author');
  const filter=panel+' input[aria-label="搜索批注"]';
  await evaluate(ui(filter)+'.focus()');
  await call('Input.insertText',{text:'lift clearance'});
  assert.deepEqual(await listOrder(),[second.id]);
  assert.equal(await evaluate('document.activeElement==='+ui(filter)),true);
  await menuAction(second.id,'定位此批注');
  await until(()=>evaluate(ui(row(second.id))+'?.getAttribute("aria-current")==="true" && Boolean('+ui(page(2)+' .pdf-selected-annotation')+')'),
    'jump from the filtered card to the real second-page annotation');
  await shot('pdf-review-search-locate-second-page');
  await evaluate(ui(filter)+'.focus();'+ui(filter)+'.select()');
  await key('Backspace',8);
  await until(async()=> (await listOrder()).length===2,'clear the search while keeping the author context');
  assert.equal(await revision(),0);
  assert.deepEqual((await preview({view:'text'})).pages,before);
  await mouseClick(row(first.id));
  await until(()=>evaluate(ui(row(first.id))+'?.getAttribute("aria-current")==="true"'),'show the originally selected annotation');

  await menuAction(first.id,'回复此批注');
  await until(()=>evaluate('document.activeElement==='+ui(input)),'focus the reply editor for the exact original comment');
  await call('Input.insertText',{text:'This reply is cancelled'});
  const earlier=await status();
  const secondThumb='.office-nav [data-office-pdf-page="2"]';
  const outside=await evaluate(`(() => {const rect=${ui(secondThumb)}.getBoundingClientRect(),view=${ui('.office-nav')}.getBoundingClientRect();
    return {x:rect.left+rect.width/2,y:Math.min(rect.top+rect.height/2,view.bottom-8)};
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...outside,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...outside,button:'left',clickCount:1});
  assert.match(await evaluate(ui(input)+'?.value'),/cancelled/);
  assert.equal(await status(),earlier);
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(draft)),'cancel the pending reply without affecting page or comment');
  assert.equal(await revision(),0);

  await menuAction(first.id,'回复此批注');
  await until(()=>evaluate('document.activeElement==='+ui(input)),'focus the editable native reply');
  const reply='Gate rechecked on the actual review page';
  await call('Input.insertText',{text:reply});
  await valueOf(draft+' input[aria-label="作者"]','Desktop review');
  await hit('post the actual reply through the comment card',draft+' '+button('提交回复'));
  const authored=await until(async()=> (await annotations()).find(item=>item.contents===reply),'persist the native reply with its parent link');
  assert.equal(authored.inReplyToRef,first.ref);
  assert.equal(authored.title,'Desktop review');
  await until(()=>evaluate('!'+ui(draft)),'settle the native reply');
  await valueOf(panel+' select[aria-label="筛选作者"]','');
  await menuAction(first.id,'展开此批注的回复');
  await until(()=>evaluate('Boolean('+ui(row(authored.id)+'[data-reply]')+')'),'show the correctly nested new reply');
  await menuAction(first.id,'解决此批注');
  await until(async()=> (await annotations()).some(item=>item.inReplyToRef===first.ref && item.state==='Completed'),'persist the note resolved state');
  await until(()=>evaluate(ui(row(first.id))+'?.textContent.includes("已解决")'),'synchronize the resolved state on the original card');
  await until(()=>evaluate(ui(page(1)+' .pdf-annotation-review-state[data-pdf-review-state="Completed"]')+'?.textContent==="已解决"'),
    'synchronize the state beside the actual annotation on its page');
  await shot('pdf-review-open-thread-and-resolved-native-state');
  await menuAction(first.id,'重新打开此批注');
  await until(async()=> (await annotations()).some(item=>item.inReplyToRef===first.ref && item.state==='None'),'persist the reopened note state');
  await until(()=>evaluate('!'+ui(row(first.id))+'?.textContent.includes("已解决")'),'clear the resolved badge without altering the reply');
  await until(()=>evaluate(ui(page(1)+' .pdf-annotation-review-state[data-pdf-review-state="None"]')+'?.textContent==="已重新打开"'),
    'replace the status icon and text on the page after reopening the annotation');
  assert.deepEqual((await preview({view:'text'})).pages,before);
  assert.deepEqual(readFileSync(join(project,comments)),originals);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,comments),join(savedChecklistSamples,'pdf-review-thread-reopened.pdf'));
  await reopenSavedOffice(comments,canvas(1));
  const reopened=await annotations();
  assert.ok(reopened.some(item=>item.id===authored.id && item.inReplyToRef===first.ref && item.contents===reply));
  assert.ok(reopened.some(item=>item.inReplyToRef===first.ref && item.state==='None'));
  assert.equal(reopened.find(item=>item.id===first.id).contents,first.contents);
  await shot('pdf-review-reply-and-state-reopened');

  await toggleMax(false);
  await openOffice(basename(dates),canvas(1));
  await showList();
  const dated=await annotations();
  assert.ok(dated.filter(item=>item.modifiedAt || item.createdAt).length>2);
  const pageSequence=await listOrder();
  await valueOf(panel+' select[aria-label="批注排序"]','time');
  const latest=await listOrder();
  assert.notDeepEqual(latest,pageSequence);
  const parsed=id=>Date.parse((dated.find(item=>item.id===id)?.modifiedAt ?? '').replace(
    /^D:(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)(\d\d)([+-]\d\d)'(\d\d)'$/u,'$1-$2-$3T$4:$5:$6$7:$8'));
  assert.ok(parsed(latest[0])>parsed(latest.at(-1)));
  assert.match(await evaluate(ui(row(latest[0])+' .muted')+'?.textContent'),/2017/u);
  assert.equal(await revision(),0);
  await shot('pdf-review-native-time-zone-sorting');
}
