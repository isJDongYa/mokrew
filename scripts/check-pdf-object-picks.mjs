import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,Image,loadImage,Path2D } from '@napi-rs/canvas';
import { objectPickFixture,picks,width,height,buildObjectPickFixture } from './pdf-object-picks-fixture.mjs';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-object-picks');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const imported=(pkg,pathname)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',pathname)));
const runtime=filename=>imported('growth.document.pdf','engine/pdfRuntime/'+filename);
const { createPdfPreviewDocumentSource }=await runtime('pdfEngine.js');
const { createPdf2DocumentSession }=await runtime('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas }=await imported('document','canvas/pdfCanvasDevice.js');
const { pdfPathShapes }=await imported('growth.web','ui/pdf-path-hit.js');
const { containingPdfObjects,nextPdfObject,pdfObjectPicks,updatePdfObjectSelection }=await imported('growth.web','ui/pdf-object-picks.js');
globalThis.Path2D=Path2D;

async function paint(file,bytes,phase,expectations) {
  const source=createPdfPreviewDocumentSource(file,bytes);
  const snapshot=await source.createPreviewSnapshot((_file,id)=>id,{textHitGeometry:true});
  const page=snapshot.pages[0];
  for(const image of page.images) {
    const resource=await source.readImageResourceBuffer(image.resourceId);
    image.imageUrl='data:image/png;base64,'+resource.buffer.toString('base64');
  }
  const canvas=createCanvas(width,height);
  await renderPdfPageToCanvas({ canvas,page,renderResources:snapshot.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)},window:{Image}} });
  writeFileSync(join(output,`pdf-86-${phase}-echo.png`),canvas.toBuffer('image/png'));
  const independent=join(output,`pdf-86-${phase}-poppler`);
  execFileSync('pdftoppm',['-png','-r','72','-singlefile',file,independent]);
  const reference=createCanvas(width,height);
  reference.getContext('2d').drawImage(await loadImage(independent+'.png'),0,0);
  for(const [x,y,color] of expectations) for(const from of [canvas,reference]) {
    const pixel=from.getContext('2d').getImageData(x,height-y,1,1).data;
    const alpha=pixel[3]/255;
    assert.ok(color.every((component,index)=>Math.abs(pixel[index]*alpha+255*(1-alpha)-component)<8),
      JSON.stringify({phase,x,y,color,pixel:[...pixel],renderer:from===canvas?'echo':'poppler'}));
  }
  return page;
}

test('Marquee, modifier toggling and native object traversal preserve independent editable targets',async()=>{
  mkdirSync(output,{recursive:true});
  const file=join(fixtures,objectPickFixture);
  const original=readFileSync(file);
  assert.deepEqual(original,buildObjectPickFixture());
  const page=await paint(file,original,'before',Object.values(picks));
  const candidates=pdfObjectPicks(page,pdfPathShapes([...page.pathHits,...page.formHits]),width,height);
  assert.deepEqual(candidates.map(({kind})=>kind),['path','form','image','path']);
  const region=containingPdfObjects(candidates,[23,162,363,257]);
  assert.deepEqual(region.map(({kind})=>kind),['path','form','image']);
  const image=region.at(-1);
  const reduced=updatePdfObjectSelection(region,[image],true);
  assert.deepEqual(reduced.map(({kind})=>kind),['path','form']);
  assert.deepEqual(updatePdfObjectSelection(reduced,[image],true),region);
  const form=nextPdfObject(candidates,[image],-1);
  assert.equal(form.kind,'form');
  assert.equal(nextPdfObject(candidates,[candidates[0]],-1),candidates.at(-1));
  const session=createPdf2DocumentSession(file,original);
  assert.equal(session.apply({kind:'pdf.deleteFormInstance',pageNumber:1,target:form.value}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const reopened=join(output,'pdf-86-native-picked-form-deleted-reopened.pdf');
  writeFileSync(reopened,saved);
  const after=await paint(reopened,saved,'reopened',[picks.path,[...picks.form.slice(0,2),[255,255,255]],picks.image,picks.distant]);
  assert.deepEqual(pdfObjectPicks(after,pdfPathShapes(after.pathHits),width,height).map(({kind})=>kind),['path','image','path']);
});
