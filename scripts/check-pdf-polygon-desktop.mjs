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
export const pdfPolygonFixtures=[fixture];

export async function checkPdfPolygonDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const sketch=stage+' .pdf-annotation-sketch';
  const hint=stage+' .pdf-sketch-hint';
  const grips=stage+' [data-pdf-annotation-vertex]';
  const source=join(project,fixture);
  const original=readFileSync(source);
  const annotations=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].annotations;
  const polygons=async()=> (await annotations()).filter(item=>item.subtype==='Polygon');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const undo=()=>hit('undo the previous polygon edit','.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo=()=>hit('redo the previous polygon edit','.office-quick-actions button[aria-label="重做"]:enabled');
  const key=async(key,code,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode});
  };
  async function point(x,y) {
    const dom='(() => {const page='+ui(stage)+';if(!page?.querySelector("canvas"))return;const b=page.getBoundingClientRect();'
      +'const x=b.left+b.width*'+x+'/510,y=b.top+b.height*(1-'+y+'/380);'
      +'return page.contains(document.elementFromPoint(x,y)) && {x,y};})()';
    return until(()=>evaluate(dom),'locate the vertex on the actual PDF paper');
  }
  const click=async (at,count=1)=>{
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:count});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',clickCount:count});
  };
  const choose=async(label,mode)=>{
    await hit('arm '+label,'.document-ribbon button[aria-label='+JSON.stringify(label)+']:enabled');
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==='+JSON.stringify(mode)),'enable the requested drawing state');
  };
  const assertGeometry=(actual,wanted)=>{
    assert.equal(actual.length,wanted.length);
    assert.ok(actual.every((value,index)=>Math.abs(value-wanted[index])<.3),JSON.stringify({actual,wanted}));
  };
  await resize(1560,1030);
  await openOffice(fixture,canvas);
  await hit('fit the whole PDF','button[aria-label="适应整页"]');
  await hit('edit the physical PDF','button.document-mode[aria-label="编辑"]');
  await hit('show PDF annotation tools','.document-ribbon [role=tab][aria-label="批注"]');
  await choose('多边形批注','polygon');
  const triangle=[[290,264],[415,264],[408,199]];
  await click(await point(...triangle[0]));
  await click(await point(...triangle[1]));
  const cursor=await point(...triangle[2]);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...cursor});
  await until(()=>evaluate(ui(sketch+' polyline')+'?.getAttribute("points").trim().split(" ").length===3'),'draw the rubber-band edge before the next point');
  await click(await point(...triangle[0]));
  await until(()=>evaluate(ui(hint)+'?.textContent.includes("三个不同")'),'reject closing the path with just two vertices');
  await key('Backspace','Backspace',8);
  await until(()=>evaluate(ui(sketch+' polyline')+'?.getAttribute("points").trim().split(" ").length===1'),'remove only the most recent point');
  await key('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(sketch)+' && !'+ui(hint)),'cancel the rest of the unfinished path');
  assert.equal((await status()).cursor,0);

  await choose('多边形批注','polygon');
  for (const value of triangle) await click(await point(...value));
  const start=await point(...triangle[0]);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...start});
  await until(()=>evaluate(ui(sketch)+'?.dataset.area==="true"'),'show the closed polygon preview near the origin');
  await shot('pdf-polygon-close-preview');
  await click(start);
  const polygon=await until(async()=> (await polygons())[0],'write the actual three native vertices');
  assertGeometry(polygon.vertices,triangle.flat());
  await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(grips)+').length===3'),'show the selected polygon’s three actual vertex handles');
  const handle=grips+'[data-pdf-annotation-vertex="1"]';
  const first=await until(()=>evaluate('(() => { const el='+ui(handle)+';if(!el)return;const b=el.getBoundingClientRect();'
    +'const x=b.left+b.width/2,y=b.top+b.height/2;return el.contains(document.elementFromPoint(x,y))&&{x,y};})()'),'locate the second vertex handle');
  const moved=await point(431,274);
  async function dragVertex(cancelled) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...first,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...moved,button:'left',buttons:1});
    await until(()=>evaluate('Boolean('+ui('.pdf-annotation-vertices[data-dragging]')+')'),'show a changed polygon shape without writing it');
    if (cancelled) await key('Escape','Escape',27);
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...moved,button:'left',clickCount:1});
  }
  await dragVertex(true);
  assert.equal((await status()).cursor,1);
  assertGeometry((await polygons())[0].vertices,triangle.flat());
  await dragVertex(false);
  const revised=await until(async()=>{
    const shape=(await polygons())[0];
    return shape.vertices[2]>425 && shape;
  },'move only the chosen vertex in the native polygon');
  assertGeometry(revised.vertices,[290,264,431,274,408,199]);
  await undo();
  await until(async()=> (await polygons())[0].vertices[2]<418,'restore the native polygon shape');
  await redo();
  await until(async()=> (await polygons())[0].vertices[2]>425,'restore the adjusted native vertex');

  await choose('云线批注','cloud');
  const cloud=[[115,130],[248,137],[260,73],[119,65]];
  for (const corner of cloud) await click(await point(...corner));
  await click(await point(...cloud.at(-1)),2);
  const cloudy=await until(async()=> (await polygons()).find(item=>item.borderEffect?.style==='C'),'write a native polygon with a cloudy border effect');
  assert.equal(cloudy.borderEffect.intensity,1);
  assertGeometry(cloudy.vertices,cloud.flat());
  assert.ok(cloudy.rect[0]<Math.min(...cloud.map(([x])=>x))-5);
  assert.deepEqual(readFileSync(source),original);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-polygons-and-cloud-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  const reopened=await polygons();
  assert.equal(reopened.length,2);
  assert.deepEqual(reopened.map(item=>item.vertices),[revised.vertices,cloudy.vertices]);
  assert.equal(reopened[1].borderEffect.style,'C');
  await shot('pdf-polygon-and-cloud-saved-reopened');
  console.log('Verified vertex drawing, incremental cancellation, two closing gestures, vertex editing, history and reopened polygon/cloud appearances.');
}
