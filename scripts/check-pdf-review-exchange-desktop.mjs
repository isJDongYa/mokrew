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
import { hash } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {pdfScopeFixtures} from './check-pdf-scope-desktop.mjs';

export const reviewExchangeFixtures=pdfScopeFixtures;
export async function checkReviewExchange(ctx){
  const {host,project,openOffice,reopenSavedOffice,saveDocument,activeDocument,toggleMax,shot,hit,
    savedChecklistSamples:out,evaluate,until}=ctx;
  const root=process.env.MOKREW_PDF_REVIEW_EXCHANGE;
  assert.ok(root,'Supply request/ and return/ with paired copies from the external reader');
  const author=process.env.MOKREW_PDF_REVIEW_AUTHOR;
  assert.ok(author?.trim(),'Supply the author prefix recorded in the returned FreeText annotations');
  const send=async(method,payload={})=>host.runtime.dispatch('document.'+method,{id:await activeDocument(),...payload});
  const status=()=>send('status');
  const image='canvas.pdf-page';
  const look=async page=>(await send('preview',{view:'workbench',page})).content;
  for(const name of reviewExchangeFixtures){
    const code=name.split('-')[1],key=author+'-'+code+'-B',reply='MOKREW-'+code;
    const local=join(project,name),source=readFileSync(local);
    const request=readFileSync(join(root,'request',name)),returned=readFileSync(join(root,'return',name));
    assert.notDeepEqual(request,returned);
    if(code==='02')assert.deepEqual(source,request);
    const prior=hash(source);
    writeFileSync(local,request);
    await openOffice(name,image);
    const state=async()=>{
      const pages=[];
      for(const n of code==='02'?[1,2,3,4]:[1,2]){
        const v=await look(n);
        const {width,height,rotation,mediaBox,cropBox,annotations=[],measurements=[]}=v.pages[0];
        const paper=await send('preview',{view:'workbench',page:n,print:true,printComments:false});
        const {textItems}=paper.content.pages[0];
        pages.push({width,height,rotation,mediaBox,cropBox,labels:v.pageLabels,measurements,
          words:textItems.map(t=>t.text),marks:annotations.filter(a=>a.measurement).map(a=>a.measurement),
          notes:annotations.filter(a=>a.subtype==='FreeText').map(a=>a.contents)});
      }
      return pages;
    };
    const sent=await state();
    if(code==='77')assert.ok(sent[0].marks.length>=2);
    const compare=async(added=[])=>{
      const pages=await state();
      const expected=structuredClone(received);
      expected[1].notes.push(...added);
      assert.deepEqual(pages,expected);
      return pages;
    };
    const focus=async n=>{
      if(await evaluate('document.querySelector(".document-reading-controls input[type=number]")?.value!=="2"'))
        await hit('inspect annotations on the second page','.document-reading-controls button[aria-label="下一页"]');
      const canvas='.pdf-stage[data-page="'+n+'"] canvas.pdf-page';
      await until(()=>evaluate('(()=>{const c=document.querySelector('+JSON.stringify(canvas)+');c?.scrollIntoView({block:"center"});return c?.width>0})()'),'see returned page '+n);
    };
    await reopenSavedOffice(name,image,()=>writeFileSync(local,returned));
    const received=await state();
    const portable=structuredClone(sent);
    portable[1].notes.push(key);
    for(const [index,page] of received.entries()){
      // The external writer serializes some boxes to three decimals. Record
      // its exact values and require our subsequent edit to keep them intact.
      const ref=portable[index];
      for(const key of ['width','height','mediaBox','cropBox']){
        if(!Array.isArray(ref[key]))assert.ok(Math.abs(page[key]-ref[key])<0.0005);
        else ref[key].forEach((x,i)=>assert.ok(Math.abs(page[key][i]-x)<0.0005));
        ref[key]=page[key];
      }
    }
    let endpoints;
    if(code==='77'){
      endpoints=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`
from pathlib import Path
import pikepdf,json,sys
def line(file):
 with pikepdf.open(file,attempt_recovery=False) as doc:
  obj=next(obj for obj in doc.pages[0].Annots if obj.get('/L'))
  measure=obj.Measure
  return dict(points=list(map(float,obj.L)),x=float(measure.X[0].C),y=float(measure.Y[0].C)*float(measure.CYX))
print(json.dumps([line(Path(sys.argv[1])/phase/sys.argv[2]) for phase in ['request','return']]))
`,root,name],{encoding:'utf8'}));
      for(const [i,side] of [sent,received].entries()){
        const {points:[x0,y0,x1,y1],x,y}=endpoints[i];
        assert.equal(x,.05);
        assert.equal(y,.02);
        const distance=Math.hypot((x1-x0)*x,(y1-y0)*y);
        const line=side[0].marks[0];
        assert.equal(line.value,distance);
        assert.equal(line.formatted,Math.floor(distance)+' m '+((distance%1)*100).toFixed(2)+' cm');
      }
      endpoints[0].points.forEach((v,i)=>assert.ok(Math.abs(v-endpoints[1].points[i])<.0005));
      // Preserve this compatibility delta in the evidence. Only the external
      // writer changed these endpoints and therefore the last displayed digit.
      const {value,formatted}=received[0].marks[0];
      Object.assign(portable[0].marks[0],{value,formatted});
    }
    assert.deepEqual(received,portable);
    await focus(2);
    await shot('pdf-return-'+code);
    await hit('edit the received PDF','button.document-mode[aria-label="编辑"]');
    const initial=await status();
    await send('pdfEdit',{revision:initial.revision,edit:{operation:'addFreeTextAnnotation',pageNumber:2,
      x:230,y:305,width:168,height:31,text:reply}});
    await compare([reply]);
    for(const direction of ['undo','redo']){
      await send('command',{direction});
      await compare(direction==='undo'?[]:[reply]);
    }
    assert.deepEqual(readFileSync(local),returned);
    await saveDocument();
    await reopenSavedOffice(name,image);
    const final=await compare([reply]);
    await focus(2);
    await shot('pdf-reply-'+code);
    copyFileSync(local,join(out,'reply-'+code+'.pdf'));
    writeFileSync(join(out,'exchange-'+code+'.json'),JSON.stringify({prior,request:hash(request),returned:hash(returned),
      reply:hash(readFileSync(local)),sent,received,final,endpoints},null,2));
    assert.deepEqual(readFileSync(join(root,'request',name)),request);
    assert.deepEqual(readFileSync(join(root,'return',name)),returned);
    await toggleMax(false);
  }
}
