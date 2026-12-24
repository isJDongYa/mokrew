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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';

const archive='pdf-core-mokrew-k222-public-record-7a2e9e566f90.pdf';
export const pdfContinuedContentFixtures=[archive];
export async function checkPdfContinuedContentDesktop(ctx) {
  const {openOffice,project,activeDocument,host,evaluate,ui,until,hit,shot,resize,valueOf,savedChecklistSamples,call}=ctx;
  const paper=page=>'.pdf-stage[data-page="'+page+'"]:not([hidden])';
  const reader='.document-reading-controls:not([hidden])';
  const source=readFileSync(join(project,archive));
  await resize(1570,990);
  await openOffice(archive,paper(1)+' canvas.pdf-page');
  const id=await activeDocument();
  const state=()=>host.runtime.dispatch('document.status',{id});
  const original=await state();
  await hit('fit the archival page',reader+' button[aria-label="适应整页"]');
  await valueOf(reader+' input[aria-label="页码"]','3');
  const canvas=ui(paper(3)+' canvas.pdf-page');
  const witness=await until(()=>evaluate('(()=>{const canvas='+canvas+';if(!canvas?.width)return;'+
    'const w=canvas.width,h=canvas.height,c=canvas.getContext("2d");let dark=0,light=0;'+
    'for(let y=4;y<h;y+=13)for(let x=4;x<w;x+=13){const [r,g,b,a]=c.getImageData(x,y,1,1).data;'+
    'if(a>220&&r<150)dark++;if(a>220&&r>210)light++;}return dark>12&&light>100&&{w,h,dark,light}})()'),
    'paint both ink and paper on the page with a split dictionary');
  const search=reader+' input[type="search"]';
  const word='intr8duced';
  await evaluate(ui(search)+'.focus()');
  await call('Input.insertText',{text:word});
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await until(()=>evaluate('Boolean('+ui(paper(3)+' .pdf-active-search i')+')'),'find a word in the first half of the split program');
  const query=async selector=>(await host.runtime.dispatch('document.preview',{id,view:'pdf-agent-ast',selector})).content;
  const record=await query({scope:'content-stream',page:3,objectNumber:45,limit:1});
  assert.equal(record.nodes[0].operator,'BDC');
  assert.deepEqual(record.nodes[0].fragments.map(item=>item.ref.objectNumber),[44,45]);
  const match=await query({scope:'search',page:3,query:word});
  assert.equal(match.items[0].parts[0].text,word);
  assert.deepEqual(await state(),original);
  assert.deepEqual(readFileSync(join(project,archive)),source);
  await shot('public-third-page-selection');
  writeFileSync(join(savedChecklistSamples??project,'page-three.json'),JSON.stringify({
    archive,sha256:createHash('sha256').update(source).digest('hex'),witness,record,match
  },null,2));
  console.log('PDF-K-F-006 PDF-K-I-001 real archive page display and search across a split dictionary verified');
}
