import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,loadImage } from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-selection-history');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const imported=(pkg,pathname)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',pathname)));
const runtime=filename=>imported('growth.document.pdf','engine/pdfRuntime/'+filename);
const { createPdfPreviewDocumentSource }=await runtime('pdfEngine.js');
const { createPdf2DocumentSession }=await runtime('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas }=await imported('document','canvas/pdfCanvasDevice.js');

async function verify(file,bytes,phase,shifted) {
  const width=612,height=792;
  const snapshot=await createPdfPreviewDocumentSource(file,bytes).createPreviewSnapshot(undefined,{page:1});
  const page=snapshot.pages[0];
  assert.deepEqual(page.annotations.find(item=>item.id==='annot:14:0').rect,shifted?[320,258,414,313]:[399,359,493,414]);
  assert.deepEqual(page.annotations.find(item=>item.id==='annot:12:0').rect,[493,612,517,636]);
  const canvas=createCanvas(width,height);
  await renderPdfPageToCanvas({canvas,page,renderResources:snapshot.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
  writeFileSync(join(output,phase+'-echo.png'),canvas.toBuffer('image/png'));
  const independent=join(output,phase+'-poppler');
  execFileSync('pdftoppm',['-f','1','-singlefile','-r','72','-png',file,independent]);
  const comparison=createCanvas(width,height);
  comparison.getContext('2d').drawImage(await loadImage(independent+'.png'),0,0);
  const red=[204,51,38],white=[255,255,255];
  for (const [x,y,color] of [[400,385,shifted?white:red],[320,284,shifted?red:white]]) {
    for (const surface of [canvas,comparison]) {
      const pixel=surface.getContext('2d').getImageData(x,height-y,1,1).data;
      const alpha=pixel[3]/255;
      assert.ok(color.every((component,index)=>Math.abs(component-pixel[index]*alpha-255*(1-alpha))<=17),
        JSON.stringify({phase,x,y,color,pixel:[...pixel],renderer:surface===canvas?'echo':'poppler'}));
    }
  }
}

test('PDF undo and redo restore exact native annotation revisions for selection history',async()=>{
  mkdirSync(output,{recursive:true});
  const file=join(fixtures,'pdf-18-annotation-review-and-measurement.pdf');
  const original=readFileSync(file);
  const session=createPdf2DocumentSession(file,original);
  await verify(file,original,'original',false);
  assert.equal(session.apply({kind:'pdf.moveAnnotation',pageNumber:1,annotationId:'annot:14:0',x:320,y:258}).changed,true);
  assert.equal(session.undo(),true);
  const undone=session.serialize();
  assert.deepEqual(undone,original);
  await verify(file,undone,'undone',false);
  assert.equal(session.redo(),true);
  const saved=session.serialize();
  const reopened=join(output,'pdf-18-selection-redo-native-reopened.pdf');
  writeFileSync(reopened,saved);
  assert.deepEqual(saved.subarray(0,original.length),original);
  await verify(reopened,saved,'redone-reopened',true);
});
