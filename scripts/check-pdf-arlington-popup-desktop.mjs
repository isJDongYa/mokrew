import assert from 'node:assert/strict';
import {basename} from 'node:path';

export const pdfPopupFixtures=['arlington-popup/pdf-popup-review-window-v20.pdf'];

export async function checkPdfPopupDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,reopenSavedOffice,resize,shot,ui,until}=context;
  const file=basename(pdfPopupFixtures[0]);
  const page='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=page+' canvas.pdf-page';
  const main=page+' [data-pdf-popup="annot:8:0"]';
  const other=page+' [data-pdf-popup="annot:10:0"]';
  const mainTrigger=page+' [data-pdf-popup-trigger="annot:8:0"]';
  const otherTrigger=page+' [data-pdf-popup-trigger="annot:10:0"]';
  const visible=selector=>evaluate(`Boolean(${ui(selector+':not([hidden])')})`);
  const projection=selector=>evaluate(`(() => {
    const note=${ui(selector)};
    const heading=note.querySelector('.pdf-popup-heading');
    const content=note.querySelector('.pdf-popup-content');
    return {title:heading.querySelector('strong').textContent,contents:content.textContent,language:content.lang,
      color:heading.style.getPropertyValue('--pdf-popup-color').trim(),hidden:note.hidden};
  })()`);
  await resize(1500,950);
  await openOffice(file,canvas);
  await until(()=>visible(main),'draw the Popup that was saved open');
  assert.deepEqual(await projection(main),{title:'Harbor reviewer',contents:'Inspect the berth before sign-off.',language:'en-GB',
    color:'rgb(25.5 114.75 191.25)',hidden:false});
  const style=selector=>evaluate(`(() => {
    const note=${ui(selector)};
    const body=getComputedStyle(note);
    const header=getComputedStyle(note.querySelector('.pdf-popup-heading'));
    const colors=[body.backgroundColor,body.color,header.backgroundColor];
    const canvas=document.createElement('canvas');
    canvas.width=3;
    canvas.height=1;
    const context=canvas.getContext('2d');
    return colors.map((color,index)=>{
      context.fillStyle=color;
      context.fillRect(index,0,1,1);
      return Array.from(context.getImageData(index,0,1,1).data);
    });
  })()`);
  const [mainBody,mainInk,mainHeader]=await style(main);
  assert.equal(mainBody[3],255,'Popup body is opaque over PDF page graphics');
  assert.equal(mainHeader[3],255,'Popup title background is opaque over PDF page graphics');
  assert.ok(mainInk.slice(0,3).some((channel,index)=>Math.abs(channel-mainBody[index])>100),'Popup text contrasts with its background');
  assert.notDeepEqual(mainHeader,mainBody,'Parent annotation color tints Popup title');
  assert.equal(await visible(other),false);
  await shot('popup-original-open');
  await hit('close the visible PDF annotation popup',main+' button[aria-label="关闭批注"]');
  await until(async()=>!(await visible(main)),'close the annotation popup in the viewer');
  assert.equal(await evaluate(`${ui(mainTrigger)}.getAttribute('aria-expanded')`),'false');
  await hit('open the other annotation via its painted note icon',otherTrigger);
  await until(()=>visible(other),'draw the second Popup with its own color and language');
  const secondary=await projection(other);
  assert.equal(secondary.title,'Contrôle est');
  assert.equal(secondary.contents,'Vérifier la seconde rampe.');
  assert.equal(secondary.language,'fr-FR');
  assert.match(secondary.color,/rgb\(51 /u);
  assert.notDeepEqual((await style(other))[2],mainHeader,'Different annotation colors paint different Popup headers');
  await shot('popup-secondary-open');
  await hit('switch to native PDF editing','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(`Boolean(${ui('.document-ribbon:not([hidden])')})`),'open the native editing ribbon');
  const id=await activeDocument();
  await host.runtime.dispatch('document.command',{id,command:{kind:'pdf.updatePopupAnnotation',annotationId:'annot:8:0',pageNumber:1,
    x:78,y:92,width:202,height:84,open:false}});
  await host.runtime.dispatch('document.save',{id});
  await reopenSavedOffice(file,canvas);
  await until(()=>evaluate(`Boolean(${ui(main)}?.hidden)`),'respect the edited initial closed state after reopening the native file');
  await hit('open the relocated Popup from the native markup annotation',mainTrigger);
  await until(()=>visible(main),'display the relocated Popup after native save and reopen');
  const box=await evaluate(`(() => {const note=${ui(main)};return [note.style.left,note.style.top,note.style.width,note.style.height]})()`);
  assert.deepEqual(box.map(value=>Math.round(parseFloat(value)*100)/100),[24.38,41.33,63.13,28]);
  assert.equal((await projection(main)).contents,'Inspect the berth before sign-off.');
  await shot('popup-reopened-moved');
  console.log('PDF 2.0 Popup native rendering, interactive state, accessible text, color and save/reopen verified');
}
