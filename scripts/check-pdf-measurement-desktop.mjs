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
import {copyFileSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const file='pdf-77-calibrated-rectilinear-measurement.pdf';
const reviewFile='pdf-18-annotation-review-and-measurement.pdf';
export const pdfMeasurementFixtures=[file,reviewFile];
export async function checkPdfMeasurementDesktop(context) {
  const {openOffice,host,activeDocument,call,hit,until,evaluate,ui,resize,shot,reopenSavedOffice,toggleMax,passed,project,saveDocument,savedChecklistSamples,valueOf,waitForForm}=context;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const review='.pdf-review-list';
  const point=(x,y,rotated=false)=>until(()=>evaluate(`(() => {
    const page=${ui('.pdf-stage[data-page="1"]:not([hidden])')},b=page?.getBoundingClientRect();if(!b?.width)return;
    const x=b.left+b.width*${rotated?y/792:x/612},y=b.top+b.height*${rotated?x/612:1-y/792};
    if (page.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'reach an actual measurement point');
  const pointer=(type,at,buttons)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons,clickCount:type==='mouseMoved'?0:1});
  const click=async at=>{await pointer('mousePressed',at,1);await pointer('mouseReleased',at,0)};
  const direction=async key=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:key==='Escape'?27:13});
  };
  const spot=(x,y,expected)=>until(()=>evaluate(`(() => {
    const paper=${ui(canvas)}; if (!paper?.width) return false;
    const pixels=paper.getContext('2d').getImageData(Math.floor(paper.width*${x}/612),Math.floor(paper.height*(792-${y})/792),1,1).data;
    return ${JSON.stringify(expected)}.every((value,index)=>Math.abs(pixels[index]-value)<=5);
  })()`),'paint the measured native line on the page');
  await resize(1540,950);
  await openOffice(file,canvas);
  await spot(130,500,[38,97,168]);
  const id=await activeDocument();
  const preview=async(number,key=id)=>(await host.runtime.dispatch('document.preview',{id:key,page:number})).content.pages[0];
  const original=await preview(1);
  const line=original.annotations.find(item=>item.name==='Metric distance');
  assert.equal(original.measurements[0].label,'Survey coordinates');
  assert.equal(line.measurement.formatted,'3 m 40.00 cm');
  await hit('enter the PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('open the annotations ribbon',ribbon+'[role="tab"][aria-label="批注"]');
  await hit('show the native annotation list',ribbon+'button[aria-label="批注列表"]');
  const row=review+' [data-pdf-review-annotation='+JSON.stringify(line.id)+']';
  await hit('select the original metric calibration',row);
  await until(()=>evaluate(ui(review)+'?.textContent.includes("比例 · X 1 pt = 0.05 m, Y 1 pt = 2 cm") && '+ui(review)+'?.textContent.includes("测量值 · 3 m 40.00 cm")'),
    'show the imported axes and formatted metric result in the review panel');
  await shot('checklist-pdf-rectilinear-calibration');
  await hit('show the paper rotation commands',ribbon+'[role=tab][aria-label="开始"]');
  const width=()=>evaluate(ui(canvas)+'.getBoundingClientRect().width');
  await hit('establish the calibrated whole-page zoom','.office-page-tools button[aria-label="适应整页"]');
  if(context.visualWidth===416) {
    // A portrait page is already width-limited at this panel size.
    await hit('establish a distinct zoom before fitting the narrow panel','.pdf-zoom-status');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="100%"'),'reset narrow zoom');
  }
  const beforeZoom=await width();
  await hit('zoom the measured page to the viewport width','.office-page-tools button[aria-label="适应宽度"]');
  const afterZoom=await until(async()=>{const size=await width();return Math.abs(size-beforeZoom)>5&&size},'change displayed page scale');
  const zoomed=await preview(1);
  assert.deepEqual(zoomed.annotations.filter(i=>i.measurement).map(i=>i.measurement),original.annotations.filter(i=>i.measurement).map(i=>i.measurement));
  console.log('Measured PDF-K-069',JSON.stringify({beforeZoom,afterZoom,values:zoomed.annotations.filter(i=>i.measurement).map(i=>i.measurement.value)}));
  await hit('rotate the live calibrated page','.office-page-tools button[aria-label="顺时针旋转视图"]');
  await hit('fit the rotated calibrated page','.office-page-tools button[aria-label="适应整页"]');
  await hit('return to native measurement comments',ribbon+'[role=tab][aria-label="批注"]');
  if (!await evaluate('Boolean('+ui(row)+')')) await hit('open the native measurement comments',ribbon+'button[aria-label="批注列表"]');
  await hit('select the same line on the rotated actual page',row);
  assert.equal((await preview(1)).annotations.find(item=>item.id===line.id).measurement.formatted,'3 m 40.00 cm');
  const terminal=await until(()=>evaluate(`(() => {
    const handle=${ui('.pdf-annotation-vertex[data-pdf-annotation-vertex="1"]')},b=handle?.getBoundingClientRect();
    if(!b?.width)return;const x=b.left+b.width/2,y=b.top+b.height/2;if(handle===document.elementFromPoint(x,y))return {x,y};
  })()`),'reach the real rotated native endpoint handle');
  const target=await point(180,460,true);
  const trace=()=>evaluate('({rect:'+ui(canvas)+'.getBoundingClientRect().toJSON(),reading:'+ui('.pdf-measurement-vertex-readout')+'?.textContent})');
  const beforeDrag=await trace();
  await pointer('mousePressed',terminal,1);
  await pointer('mouseMoved',target,1);
  await until(()=>evaluate(`(() => {const line=${ui('.pdf-measurement-vertex-readout:not([hidden])')}?.textContent;
      return line?.includes(' m · X 1 pt') && Math.abs(Number.parseFloat(line)-4)<.055;})()`),
    'recalculate physical distance and keep the imported scale during the live endpoint drag').catch(async error=>{
      await shot('pdf-rotated-distance-drag-diagnostic');
      throw new Error(error.message+' '+JSON.stringify(await evaluate(`({text:${ui('.pdf-measurement-vertex-readout')}?.textContent,
        dragging:Boolean(${ui('.pdf-annotation-vertices[data-dragging]')}),
        stage:${ui('.pdf-stage[data-page="1"] .pdf-surface')}?.style.transform})`)),{cause:error});
    });
  const moved=await trace();
  await shot('pdf-rotated-native-distance-endpoint-and-scale');
  console.log('Distance drag',JSON.stringify({beforeDrag,moved,releasing:await trace(),terminal,target}));
  await pointer('mouseReleased',target,0);
  const distance=await until(async()=>{
    const now=(await preview(1)).annotations.find(item=>item.id===line.id);
    return Math.abs(now.measurement.value-4)<.06 && now;
  },'write the measured distance in the actual page coordinate system').catch(async error=>{
    await shot('pdf-measurement-after-release');
    const current=(await preview(1)).annotations.find(item=>item.id===line.id);
    console.error(JSON.stringify({vertices:current?.linePoints??current?.vertices,measurement:current?.measurement,
      active:await evaluate("document.activeElement?.className"),terminal,target}));
    throw error;
  });
  assert.ok(Math.abs(distance.measurement.value-Number.parseFloat(moved.reading))<1e-6,
    'saved endpoint must match the visible preview, including across a whole-page refit');
  await hit('undo the endpoint edit','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await preview(1)).annotations.find(item=>item.id===line.id).measurement.formatted==='3 m 40.00 cm','restore the original calibrated distance');
  await hit('redo the endpoint edit','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await preview(1)).annotations.find(item=>item.id===line.id).measurement.value===distance.measurement.value,'restore the adjusted length');
  await saveDocument();
  await reopenSavedOffice(file,canvas);
  const reopened=await preview(1,await activeDocument());
  assert.equal(reopened.annotations.find(item=>item.id===line.id).measurement.value,distance.measurement.value);
  assert.deepEqual(reopened.measurements,original.measurements);
  await shot('checklist-pdf-rectilinear-calibration-reopen');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-77-measurement-desktop-reopened.pdf'));
  }
  await toggleMax(false);
  await openOffice(reviewFile,canvas);
  const source=join(project,reviewFile), originalArea=readFileSync(source);
  await hit('fit the native area measurement source','button[aria-label="适应整页"]');
  await hit('edit the area measurement copy','button.document-mode[aria-label="编辑"]');
  await hit('activate area and perimeter tools',ribbon+'[role=tab][aria-label="批注"]');
  const tool=label=>hit(label,ribbon+'button[aria-label='+JSON.stringify(label)+']:enabled');
  const hint='.pdf-sketch-hint:not([hidden])';
  // Avoid rounding the calibration fixture's integer vertices at a fractional fit scale.
  if(await evaluate(ui('.pdf-zoom-status')+'.textContent!=="100%"'))await hit('use actual size for integer calibration points','.pdf-zoom-status');
  await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="100%"'),'actual size');
  const centerRegion=()=>until(()=>evaluate(`(()=>{
    const view=${ui('.document-body.pdf-document')},paper=${ui(canvas)}?.getBoundingClientRect(),r=view?.getBoundingClientRect();
    if(!paper?.width||!r?.width)return false;
    view.scrollBy(paper.x+paper.width*235/612-r.left-view.clientWidth/2,paper.y+paper.height*(1-390/792)-r.top-view.clientHeight/2);
    return true;
  })()`),'center the calibrated paper');
  await centerRegion();
  const [a,b,c,d]=await Promise.all([[185,350],[285,350],[285,430],[185,430]].map(([x,y])=>point(x,y)));
  await tool('面积测量');
  await click(a);await click(b);
  await pointer('mouseMoved',c,0);
  await until(()=>evaluate(`${ui(hint)}?.textContent.includes('闭合') && !${ui(hint)}.textContent.includes('²')`),'show open accumulated length without an area');
  await direction('Escape');
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor,0);
  await tool('面积测量');
  await click(a);await click(b);await click(c);await click(d);
  await pointer('mouseMoved',a,0);
  await until(()=>evaluate(`${ui(hint)}?.textContent.includes('cm²') && ${ui('.pdf-annotation-sketch')}?.dataset.area==='true'`),
    'report area only when the pointer intentionally closes the traced region');
  await shot('pdf-closed-native-area-preview-with-perimeter');
  await click(a);
  const scale='.form-popover input[aria-label="每 72 个页面单位对应的长度"]';
  await until(()=>evaluate('Boolean('+ui(scale)+')'),'review the actual closed polygon calibration');
  await valueOf(scale,'7.2');
  await hit('commit the area geometry with an explicit scale','.form-popover button[type=submit]:enabled');
  const find=async(type)=> (await preview(1,await activeDocument())).annotations.find(item=>item.subtype===type && item.measurement?.unitPerPoint===.1);
  const area=await until(()=>find('Polygon'),'write the native calibrated polygon');
  assert.ok(Math.abs(area.measurement.value-80)<1);
  await waitForForm();
  await tool('周长测量');
  await until(()=>evaluate('Boolean('+ui('[data-pdf-drawing="perimeter"]')+')'),'activate the independent perimeter tool on the latest native revision');
  await centerRegion();
  for (const [x,y] of [[185,350],[285,350],[285,430],[185,430],[185,350]]) await click(await point(x,y));
  await hit('commit the closed path length','.form-popover button[type=submit]:enabled');
  const perimeter=await until(()=>find('PolyLine'),'write a separate native perimeter path');
  assert.ok(Math.abs(perimeter.measurement.value-36)<.2);
  assert.deepEqual(perimeter.vertices.slice(-2),perimeter.vertices.slice(0,2));
  await waitForForm();
  assert.deepEqual(readFileSync(source),originalArea);
  await saveDocument();
  await reopenSavedOffice(reviewFile,canvas);
  assert.equal((await find('Polygon')).measurement.value,area.measurement.value);
  assert.equal((await find('PolyLine')).measurement.value,perimeter.measurement.value);
  if(savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-18-actual-perimeter-and-area-reopened.pdf'));
  await shot('pdf-native-area-and-perimeter-reopened');
  passed('PDF-P256');
}
