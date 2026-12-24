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
import {pdfClusterVariant} from './pdf-cluster-fixture.mjs';
import {cidFixture,width,height} from './pdf-cid-font-fixture.mjs';

const name='pdf-60-ligature-selection.pdf';
export const pdfClusterSelectionFixtures=[[cidFixture,name]];

export async function checkPdfClusterSelectionDesktop(ctx) {
  const {activeDocument,call,evaluate,hit,host,openOffice,project,resize,savedChecklistSamples,shot,ui,until}=ctx;
  const file=join(project,name),output=savedChecklistSamples??project;
  const input=pdfClusterVariant(readFileSync(file),{ligature:true});
  writeFileSync(file,input);
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  await resize(1520,990);
  await openOffice(name,paper);
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const start=await status();
  await hit('fit the native CID page','.document-reading-controls button[aria-label="适应整页"]');
  const geometry=await until(()=>evaluate('(()=>{'+
    'const span=[...document.querySelectorAll(".pdf-stage .pdf-text span")].find(s=>s.textContent==="Ωffi🚀");'+
    'if(!span)return;const stage='+ui(paper)+'.getBoundingClientRect();'+
    'return {stage:stage.toJSON(),line:span.getBoundingClientRect().toJSON()}})()'),'expose the three original glyphs');
  const {stage}=geometry;
  const at=(x,y=266)=>({x:stage.x+x*stage.width/width,y:stage.y+(height-y)*stage.height/height});
  const move=(type,x)=>call('Input.dispatchMouseEvent',{type,...at(x),button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  const checks=[];
  for (const [from,to,expected] of [[57,81,'ffi'],[81,57,'ffi'],[85,104,'🚀']]){
    await move('mousePressed',from);
    await move('mouseMoved',(from+to)/2);
    await move('mouseMoved',to);
    await move('mouseReleased',to);
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
    const selection=await evaluate('(()=>{const sel=getSelection(),data=new DataTransfer();'+
      'const event=new ClipboardEvent("copy",{bubbles:true,cancelable:true,clipboardData:data});document.dispatchEvent(event);'+
      'return {text:sel.toString(),anchor:sel.anchorOffset,focus:sel.focusOffset,copied:data.getData("text/plain"),handled:event.defaultPrevented}})()');
    checks.push({from,to,expected,selection});
    writeFileSync(join(output,'selection.json'),JSON.stringify({geometry,checks},null,2));
    await shot('cluster-'+from+'-'+to);
    assert.equal(selection.handled,true);
    assert.equal(selection.copied,expected);
    assert.equal(selection.text,expected);
    assert.deepEqual([selection.anchor,selection.focus],expected==='🚀'?[4,6]:from<to?[1,4]:[4,1]);
  }
  assert.deepEqual(await status(),start);
  assert.deepEqual(readFileSync(file),input);
  writeFileSync(join(output,'ligature-input.pdf'),input);
  console.log('PDF-S03-014 PDF-K-I-005 whole ligature and surrogate-pair pointer selection and local copy verified');
}
