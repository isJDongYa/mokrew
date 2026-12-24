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

const fixture='pdf-ui-overlap-routing-20261210.pdf';
export const pdfLinkEditFixtures=[fixture];
const linkAtlas='pdf-64-passive-action-trigger-atlas.pdf';
export const pdfExternalLinkFixtures=[linkAtlas];

export async function checkPdfExternalLinksDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,
  project,resize,shot,ui,until,valueOf}) {
  const source=join(project,linkAtlas);
  const original=readFileSync(source);
  const stage=number=>'.pdf-stage[data-page="'+number+'"]:not([hidden])';
  const canvas=stage(1)+' canvas.pdf-page';
  const destination='https://example.invalid/inspection';
  const link=stage(1)+' button[data-pdf-link][aria-label='+JSON.stringify('打开链接 · '+destination)+']';
  const dialog='.pdf-link-confirmation[role="dialog"]';
  const accept=dialog+' button[aria-label="打开外部链接"]';
  const canceled=dialog+' button[aria-label="取消"]';
  const tool=label=>'.document-reading-controls button[aria-label='+JSON.stringify(label)+']';
  const intents=()=>evaluate('window.pdfObservedOpen');
  await resize(1540,990);
  await openOffice(linkAtlas,canvas);
  await hit('fit the genuine external and passive action sheet',tool('适应整页'));
  await evaluate(`(() => {
    const original=window.open;
    window.pdfObservedOpen=[];
    window.open=(...fields)=>{window.pdfObservedOpen.push(fields);return null};
    window.pdfRestoreOpen=()=>{window.open=original;delete navigator.onLine};
    window.pdfOnline=false;
    Object.defineProperty(navigator,'onLine',{configurable:true,get:()=>window.pdfOnline});
  })()`);
  try {
    await until(()=>evaluate('Boolean('+ui(link)+')'),'lay out the actual authored link on page one');
    await mouseClick(link);
    await until(()=>evaluate(`${ui(dialog+' .pdf-link-address')}?.textContent===${JSON.stringify(destination)}
      && ${ui(accept)}?.disabled && ${ui(dialog+' [role=status]')}?.textContent.includes('离线')`),
      'show the entire exact destination and explain the offline state before the host can open it');
    assert.deepEqual(await intents(),[]);
    await shot('pdf-link-offline-address-and-disabled-host-open');
    await evaluate('window.pdfOnline=true; window.dispatchEvent(new Event("online"))');
    await until(()=>evaluate(ui(accept)+'?.disabled===false'),'let the same destination become available when the device is online');
    await mouseClick(canceled);
    await until(()=>evaluate('!'+ui(dialog)+' && document.activeElement==='+ui(link)),
      'cancel and restore the original native link focus');
    assert.deepEqual(await intents(),[]);

    const [from,to]=await until(()=>evaluate(`(() => {
      const label=[...document.querySelectorAll(${JSON.stringify(stage(1)+' .pdf-text span')})]
        .find(item=>item.textContent==='URI / link activation');
      if (!label?.firstChild) return;
      const data=label.firstChild,range=document.createRange();
      const points=[0,data.length-1].map((offset,index)=>{
        range.setStart(data,offset);range.setEnd(data,offset+1);
        const b=range.getBoundingClientRect();return {x:b.left+b.width*(index ? .97 : .08),y:b.top+b.height*.5};
      });
      if (points.every(({x,y})=>${ui(link)}.contains(document.elementFromPoint(x,y)))) return points;
    })()`),'locate native characters under the real link hit area');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
    await until(()=>evaluate('getSelection().toString().includes("URI / link") && !'+ui(dialog)),
      'dragging from a link selects its genuine native characters without opening it');
    assert.deepEqual(await intents(),[]);

    await mouseClick(link);
    await until(()=>evaluate('Boolean('+ui(accept+':enabled')+')'),'show the correct external target on an explicit click');
    await mouseClick(accept);
    await until(async()=> (await intents()).length===1,'deliver exactly one approved target to the external window handler');
    assert.deepEqual(await intents(),[[destination,'_blank','noopener,noreferrer']]);
    for (const label of ['Launch','GoToR']) {
      const unavailable=stage(1)+' button[data-pdf-link-unavailable][aria-label='+JSON.stringify('链接不可用 · '+label)+']';
      await mouseClick(unavailable);
      await until(()=>evaluate(ui('#notice')+'?.innerText.includes("目标或动作不可用")'),'explain that the source action has no applicable host destination');
      assert.equal(await evaluate('Boolean('+ui(dialog)+')'),false);
    }
    await valueOf('.document-reading-controls input[aria-label="页码"]','2');
    const submit=stage(2)+' button[data-pdf-link-unavailable][aria-label="链接不可用 · SubmitForm"]';
    await until(()=>evaluate('Boolean('+ui(submit)+')'),'paint the authored submission link as unavailable in the reader');
    await mouseClick(submit);
    assert.deepEqual(await intents(),[[destination,'_blank','noopener,noreferrer']]);
    assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
    assert.deepEqual(readFileSync(source),original);
    await shot('pdf-external-actions-keep-the-source-workbench');
  } finally { await evaluate('window.pdfRestoreOpen()'); }
}

export async function checkPdfLinkEditDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const page='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=page+' canvas.pdf-page';
  const ribbon=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']';
  const form='.form-popover';
  const newLink=form+' input[aria-label="目标页码"]';
  const submit=form+' button[type=submit]';
  const original=readFileSync(join(project,fixture));
  const draft=page+' .pdf-link-placement';
  const mode=name=>until(()=>evaluate(ui('.pdf-document')+`?.dataset.pdfTool===${JSON.stringify(name)}`),'use the '+name+' canvas mode');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const links=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].annotations.filter(item=>item.subtype==='Link');
  const box=[282,151,405,182];
  async function point(x,y) {
    return until(()=>evaluate(`(() => {
      const p=${ui(page)}; if(!p?.querySelector('canvas')) return;
      const b=p.getBoundingClientRect(), x=b.left+b.width*${x}/510, y=b.top+b.height*(1-${y}/380);
      if (p.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'locate a native point in the actual paper');
  }
  async function move(type, point) {
    await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
  }
  const escape=async()=>{
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  };
  const dragBox=async()=>{
    await hit('arm the page link drawing tool',ribbon('在页上创建链接'));
    await until(()=>evaluate('Boolean('+ui('.pdf-document[data-pdf-drawing="link-area"]')+')'),'arm link drawing');
    const from=await point(box[0],box[3]),to=await point(box[2],box[1]);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...from});
    await move('mousePressed',from);
    await move('mouseMoved',to);
    await until(()=>evaluate('Boolean('+ui(page+' .pdf-annotation-sketch[data-area="true"] polyline')+')'),'show the temporary link rectangle')
      .catch(async error=>{
        await shot('pdf-link-drawing-diagnostic');
        const live=await evaluate(`({ tool:${ui('.pdf-document')}?.dataset.pdfTool, drawing:${ui('.pdf-document')}?.dataset.pdfDrawing,
          from:document.elementFromPoint(${from.x},${from.y})?.outerHTML.slice(0,180),
          to:document.elementFromPoint(${to.x},${to.y})?.outerHTML.slice(0,180),
          sketch:${ui('.pdf-annotation-sketch')}?.outerHTML.slice(0,340) })`);
        throw new Error(error.message+' '+JSON.stringify(live),{cause:error});
      });
    await move('mouseReleased',to);
    await until(()=>evaluate('Boolean('+ui(draft)+' && '+ui(newLink)+')'),'anchor the link options to their source rectangle');
  };

  await resize(1530,980);
  await openOffice(fixture,canvas);
  await hit('fit the source paper','button[aria-label="适应整页"]');
  await hit('enter native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('show document edit tools','.document-ribbon [role=tab][aria-label="编辑"]');
  await mode('content');
  await hit('activate explicit link editing',ribbon('链接编辑模式'));
  await mode('link');
  await until(()=>evaluate(`getComputedStyle(${ui(page+' .pdf-link-target-outline')}).display==='block'`),'expose the link targets without interactive navigation');
  const existing=await point(94,235);
  await move('mousePressed',existing);
  await move('mouseReleased',existing);
  await until(()=>evaluate(`${ui(ribbon('编辑选中链接'))}?.disabled===false && ${ui('.pdf-page-status')}?.textContent.startsWith('1 / 2')`),
    'select the existing link underneath other PDF objects without following it');
  const linkFrame=page+' .pdf-annotation-transform[data-pdf-link]';
  await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(linkFrame+' button')}).length===8`),'show link-specific editing grips');
  await shot('pdf-link-edit-mode');
  const previous=(await links())[0];
  const originalBox=previous.rect;
  const handle=linkFrame+' .pdf-image-transform-handle[data-pdf-image-corner="1,.5"], '+linkFrame+' .pdf-image-transform-handle[data-pdf-image-corner="1,0.5"]';
  const edge=await until(()=>evaluate(`(() => {
    const item=${ui(handle)};if(!item)return;
    const b=item.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    if(item.contains(document.elementFromPoint(x,y)))return{x,y};
  })()`),'locate the right grip of the existing link');
  await move('mousePressed',edge);
  await move('mouseMoved',{x:edge.x+33,y:edge.y});
  await until(()=>evaluate('Boolean('+ui(linkFrame+'[data-pdf-image-dragging]')+')'),'preview a new link width locally');
  await move('mouseReleased',{x:edge.x+33,y:edge.y});
  const resized=await until(async()=>{
    const link=(await links())[0];
    return link.rect[2]>originalBox[2]+8 && link;
  },'write the resized native link rectangle');
  assert.equal(resized.destination.pageNumber,previous.destination.pageNumber);
  await hit('undo the link size change','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await links())[0].rect[2]===originalBox[2],'restore the exact original Link rectangle');
  await until(()=>evaluate('Boolean('+ui(canvas)+'?.width)'),'remount the editable paper after undoing the link transform');
  await evaluate(ui(canvas)+'.focus({preventScroll:true})');
  await escape();
  await mode('content');
  await until(()=>evaluate('!'+ui(linkFrame)),'hide the link frame on returning to text editing');

  await dragBox();
  const drawn=await evaluate(ui(draft)+'.style.cssText');
  await valueOf(newLink,'2');
  assert.equal(await evaluate(ui(draft)+'.style.cssText'),drawn);
  await escape();
  await waitForForm();
  await until(()=>evaluate('!'+ui(draft)),'clear the unconfirmed link placement');
  assert.equal((await links()).length,1);
  await dragBox();
  await valueOf(newLink,'9');
  await hit('reject an invalid PDF page destination',submit);
  await until(()=>evaluate(`${ui(submit)} && !${ui(submit)}.disabled`),'retain the link form after invalid input');
  assert.equal((await status()).cursor,0);
  await valueOf(newLink,'2');
  await hit('confirm the corrected link destination',submit);
  const added=await until(async()=>{const entries=await links();return entries.length===2 && entries[1]},'write the new PDF Link annotation');
  assert.ok(added.rect.every((value,index)=>Math.abs(value-box[index])<.25),JSON.stringify(added.rect));
  assert.equal(added.destination.pageNumber,2);
  await waitForForm();
  await until(()=>evaluate('!'+ui(draft)),'remove the link placement preview');
  await hit('undo the creation of the separate link','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await links()).length===1,'remove only the new link');
  await hit('redo the creation of the PDF link','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await links()).length===2,'restore the link geometry and destination');
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-native-link-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  assert.equal((await links())[1].destination.pageNumber,2);
  assert.equal(await evaluate('Boolean('+ui('.pdf-link-placement,.pdf-link-target-outline:not([hidden])')+')'),false);
  const to=await point((box[0]+box[2])/2,(box[1]+box[3])/2);
  await move('mousePressed',to);
  await move('mouseReleased',to);
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("2 / 2")'),'follow the saved native link from reading mode');
  await shot('pdf-native-link-reopened');
  console.log('Verified explicit link selection, area drawing, correction, history and the reopened destination.');
}
