import assert from 'node:assert/strict';
import {copyFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const fixture='pdf-91-linked-contents-pages.pdf';
export const pdfLinkedContentsFixtures=[fixture];

export async function checkPdfLinkedContentsDesktop({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,until,evaluate,ui,
  project,hit,valueOf,waitForForm,shot,toggleMax,resize,passed,savedChecklistSamples}) {
  const canvas=page=>'.pdf-stage[data-page='+JSON.stringify(String(page))+']:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const reader='.document-reading-controls:not([hidden]) ';
  const part=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench',page,pageOffset:page-1,pageLimit:1})).content.pages[0];
  const read=page=>until(()=>evaluate(String.raw`(() => {
    const canvas=${ui(canvas(page))};
    if(!canvas?.width || !canvas?.height) return false;
    const data=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
    let blue=0;
    for(let i=0;i<data.length;i+=4) if(data[i+3]>128&&data[i+2]>data[i]+25&&data[i]<70) blue++;
    return blue>250 && blue;
  })()`),'paint actual contents page '+page);
  const goto=async page=>{
    await until(()=>evaluate('Boolean('+ui(reader+'input[type=number]')+')'),'restore the PDF page input');
    await valueOf(reader+'input[type=number]',String(page));
    await until(()=>evaluate('Boolean('+ui(canvas(page))+')'),'mount target PDF page '+page);
  };
  await resize(1500,1000);
  await openOffice(fixture,canvas(1));
  await hit('switch to native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('open the page organization tools',ribbon+'[role=tab][aria-label="页面"]');
  await hit('generate a visible linked table of contents',ribbon+'button[aria-label="生成链接目录"]');
  await valueOf('.form-popover input[aria-label="目录标题"]','巡检目录');
  await hit('create the native contents pages','.form-popover button[type=submit]');
  await waitForForm();
  const first=await part(1);
  assert.equal(first.textItems[0].text,'巡检目录');
  assert.equal(first.textItems[1].text,'港口巡检');
  assert.equal(first.annotations.length,27);
  await read(1);
  await shot('pdf-91-native-linked-contents-first-page');
  await saveDocument();
  await reopenSavedOffice(fixture,canvas(1));
  await hit('show one paper page at a time',reader+'button[aria-label="单页查看"]');
  await goto(2);
  await read(2);
  const second=await part(2);
  assert.equal(second.annotations.length,8);
  const link=second.annotations.at(-1);
  assert.equal(link.destination.pageNumber,6);
  assert.equal(link.destination.name,'Calibration target');
  await shot('pdf-91-reopened-linked-contents-second-page');
  await hit('follow the actual generated link after native save and reopen',
    '.pdf-stage:not([hidden]) [data-pdf-link='+JSON.stringify(link.id)+']');
  await until(()=>evaluate('Boolean('+ui(canvas(6))+')'),'jump to the original calibration page');
  assert.equal((await part(6)).textItems[0].text,'Calibration room');
  await shot('pdf-91-linked-contents-follow-to-original-page');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-91-linked-contents-desktop-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-E130');
}
