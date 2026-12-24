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
import {copyFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const file='pdf-76-print-marks-and-tagged-destinations.pdf';
export const pdfPrintDestinationsFixtures=[file];

export async function checkPdfPrintDestinationsDesktop({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,evaluate,until,
  shot,passed,hit,valueOf,waitForForm,toggleMax,resize,project,savedChecklistSamples,ui}) {
  const paper=page=>'.pdf-stage[data-page='+JSON.stringify(String(page))+']:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const reading='.document-reading-controls:not([hidden]) ';
  const media='.pdf-special-annotations[open]';
  const catalog='.pdf-catalog-details[open]';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const command=label=>ribbon+button(label);
  const tab=label=>ribbon+'[role=tab][aria-label='+JSON.stringify(label)+']';
  const preview=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const single=()=>hit('show one PDF page at a time',reading+button('单页查看'));
  const goto=async page=>{
    const number=reading+' input[type=number]';
    await until(()=>evaluate('Boolean('+ui(number)+')'),'restore the reading page-number control');
    await valueOf(number,String(page));
  };
  const edit=async()=>{
    if((await host.runtime.dispatch('document.status',{id:await activeDocument()})).mode!=='edit')
      await hit('enter native PDF editing','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(tab('批注'))+')'),'show PDF editing tools');
  };
  const read=()=>hit('return to PDF reading tools',button('只读'));
  const close=modal=>hit('close PDF inspection',modal+' '+button('关闭'));
  const shape=(page,x,y,expected)=>until(()=>evaluate(`(() => {
    const canvas=${ui(paper(page))};
    if(!canvas?.width) return false;
    const pixel=Array.from(canvas.getContext('2d').getImageData(Math.round(${(x-8)/464}*canvas.width),Math.round(${(372-y)/364}*canvas.height),1,1).data);
    return pixel[3]===255 && ${JSON.stringify(expected)}.every((channel,i)=>Math.abs(channel-pixel[i])<=5) && pixel;
  })()`),'paint real PDF page '+page+' in the current document viewport');
  const crop=page=>shape(page,31,347,[0,0,0]);
  const destination=page=>shape(page,265,122,[64,140,94]);
  const text=async(selector,terms)=>until(()=>evaluate(`(() => {
    const row=${ui(selector)};
    return !!row && ${JSON.stringify(terms)}.every(term=>row.textContent.includes(term));
  })()`),'show '+terms.join(' · '));
  const inspectMarks=async()=>{
    await hit('show annotation ribbon',tab('批注'));
    await hit('inspect native printer mark',command('媒体与印刷批注'));
    await text(media+' [data-pdf-special-annotation="PrinterMark"]',['CropMarks','Crop marks','TrimBox','BleedBox']);
    await text(media+' [data-pdf-printer-mark-box="TrimBox"]',['相交','左','上']);
    await close(media);
  };
  const inspectDestinations=async(logical,fallback)=>{
    await hit('open native Edit tools',tab('编辑'));
    await hit('inspect structured destinations',command('格式声明与输出意图'));
    await text(catalog+' [data-pdf-structure-destination="Harbor direct"]',['harbor-target','H1','页 '+logical]);
    await text(catalog+' [data-pdf-structure-destination="Harbor dual"]',['harbor-target','H1','页 '+logical,'后备页 '+fallback]);
  };
  const pdfLink=id=>'.pdf-stage:not([hidden]) [data-pdf-link='+JSON.stringify(id)+']';
  await resize(1600,1000);
  await openOffice(file,paper(1));
  await single();
  const before=await crop(1);
  const start=await preview(1);
  const direct=start.pages[0].annotations.find(row=>row.subtype==='Link' && row.destination?.pageNumber===3);
  assert.ok(direct);
  await hit('follow the link targeting a native tagged heading',pdfLink(direct.id));
  const originalTarget=await destination(3);
  await edit();
  await inspectDestinations(3,2);
  await shot('pdf-76-structure-destination-and-explicit-fallback');
  await close(catalog);
  await hit('open Page ribbon',tab('页面'));
  await hit('move the tagged current page',command('移动页'));
  await valueOf('.form-popover input[aria-label="移到页码"]','1');
  await hit('commit the reordered page tree','.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(file,paper(1));
  assert.deepEqual(await destination(1),originalTarget);
  let state=await preview(2);
  assert.equal(state.outline[0].pageNumber,1);
  assert.equal(state.namedDestinations.find(row=>row.name==='Harbor dual').pageNumber,3);
  assert.equal(state.namedDestinations.find(row=>row.name==='Harbor dual').structureDestination.pageNumber,1);
  assert.equal(state.pages[0].annotations.find(row=>row.id===direct.id).destination.pageNumber,1);
  await goto(2);
  assert.deepEqual(await crop(2),before);
  await edit();
  await inspectMarks();
  await inspectDestinations(1,3);
  await shot('pdf-76-reopened-structure-destination-and-explicit-fallback');
  await close(catalog);
  await read();
  await goto(2);
  await hit('follow the physical link after native save and reopen',pdfLink(direct.id));
  assert.deepEqual(await destination(1),originalTarget);
  await shot('pdf-76-reopened-and-followed-structure-destination');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-76-print-destinations-desktop-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-P310','PDF-P314');
}
