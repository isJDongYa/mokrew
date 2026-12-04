import assert from 'node:assert/strict';
import {copyFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const file='pdf-77-calibrated-rectilinear-measurement.pdf';
export const pdfMeasurementFixtures=[file];
export async function checkPdfMeasurementDesktop(context) {
  const {openOffice,host,activeDocument,hit,until,evaluate,ui,resize,shot,reopenSavedOffice,toggleMax,passed,project,savedChecklistSamples}=context;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const review='.pdf-review-list';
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
  await host.runtime.dispatch('document.command',{id,command:{kind:'pdf.updateShapeAnnotation',shapeType:'Line',pageNumber:1,
    annotationId:line.id,geometry:[100,460,180,460],width:4,color:[.15,.52,.27]}});
  await host.runtime.dispatch('document.save',{id});
  await reopenSavedOffice(file,canvas);
  await spot(130,460,[38,133,69]);
  const reopened=await preview(1,await activeDocument());
  assert.equal(reopened.annotations.find(item=>item.id===line.id).measurement.formatted,'4 m');
  assert.deepEqual(reopened.measurements,original.measurements);
  await shot('checklist-pdf-rectilinear-calibration-reopen');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-77-measurement-desktop-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-P256');
}
