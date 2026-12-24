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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const original = 'comparison-45-cal-poly-cerebellum-10-pdfvt1.pdf';
const authored = 'pdf-45-harbor-variable-print-parts.pdf';
export const pdfVtFixtures = [original,authored];

export async function checkPdfVtPartsDesktop({openOffice, activeDocument, reopenSavedOffice, saveDocument,
  evaluate, until, shot, passed, hit, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, host, ui}) {
  const paper = page=>'.pdf-stage[data-page="'+page+'"]:not([hidden]) canvas.pdf-page';
  const reader = '.document-reading-controls:not([hidden])';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const catalog = '.pdf-catalog-details[open]';
  const button = label=>'button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const edit = async () => {
    await hit('open the PDF editor','button.document-mode[aria-label="编辑"]');
    await hit('open the Edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  };
  const preview = async page => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const show = () => hit('open the structure catalog',ribbon+button('格式声明与输出意图'));
  const close = () => hit('close the structure catalog',catalog+' '+button('关闭'));
  const row = id=>catalog+' [data-pdf-part-id="dpart:'+id+'"]';
  const record = (id,text)=>until(() => evaluate(`Boolean(${ui(row(id))}?.textContent.startsWith(${JSON.stringify(text)}))`), 'show print record '+text);
  const headline = page=>until(() => evaluate(`Boolean(${ui(paper(page))}?.nextElementSibling?.textContent.includes('CEREBELLUM'))`),
    'show the recovered single-byte Type 1 caption on physical page '+page);
  const colored = (number,previous)=>until(() => evaluate(`(() => {
    const page=${ui(paper(number))};
    if(!page?.width) return false;
    const pixels=page.getContext('2d').getImageData(0,0,page.width,page.height).data;
    let hash=2166136261, colored=0;
    for(let y=0;y<page.height;y+=4) for(let x=0;x<page.width;x+=4){
      const i=(y*page.width+x)*4, r=pixels[i], g=pixels[i+1], b=pixels[i+2], a=pixels[i+3];
      if(a===255 && Math.max(r,g,b)-Math.min(r,g,b)>16) colored++;
      hash=Math.imul(hash^(r|(g<<8)|(b<<16)|(a<<24)),16777619)>>>0;
    }
    return colored>50 && hash!==${previous ?? 'undefined'} && hash;
  })()`),'paint distinct actual page pixels on physical page '+number,20000);
  const set = (label,val)=>valueOf('.form-popover input[aria-label='+JSON.stringify(label)+']',val);

  await resize(1500,950);
  await openOffice(original,paper(1));
  const file = join(project,original);
  const originalBytes=readFileSync(file);
  await hit('show one published record page at a time',reader+' '+button('单页查看'));
  await headline(1);
  const first = await colored(1);
  await valueOf(reader+' input[type=number]','14');
  await headline(14);
  await colored(14,first);
  await shot('pdf-vt-original-record-two-page-fourteen');
  await valueOf(reader+' input[type=number]','130');
  await colored(130,first);
  const parsed = await preview(130);
  assert.ok(parsed.profileDeclarations.some(profile=>profile.label==='PDF/VT-1'));
  assert.equal(parsed.documentParts.pageLinks.filter(link=>link.verified).length,130);
  assert.deepEqual(parsed.documentParts.nodes.filter(part=>part.depth===1).map(part=>[part.pageCoverage.first,part.pageCoverage.last]),
    Array.from({length:10},(_,index)=>[index*13+1,index*13+13]));
  await edit();
  await show();
  await record('831:0','Record 1 · 1–13');
  await record('947:0','Record 2 · 14–26');
  await record('1879:0','Record 10 · 118–130');
  await shot('pdf-vt-cal-poly-record-and-page-associations');
  await close();
  assert.deepEqual(readFileSync(file),originalBytes);
  await toggleMax(false);

  await openOffice(authored,paper(1));
  await edit();
  await hit('edit authored document part boundaries',ribbon+button('文档部分页范围'));
  await set('结束页 · North Pier','2');
  await set('起始页 · South Pier','3');
  await hit('apply native PDF part edit','.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(authored,paper(1));
  const reopened=(await preview(1)).documentParts;
  assert.deepEqual(reopened.pageLinks.map(link=>[link.pageNumber,link.partRef,link.verified]),[[1,'10:0',true],[2,'10:0',true],[3,'11:0',true]]);
  await edit();
  await show();
  await record('10:0','Press batch · 1–2');
  await record('11:0','Press batch · 3–3');
  await shot('pdf-vt-authored-boundaries-saved-then-reopened');
  await close();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,authored),join(savedChecklistSamples,'pdf-45-vt-boundaries-desktop-native-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-V037');
}
