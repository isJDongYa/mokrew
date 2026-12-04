import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,loadImage,Image } from '@napi-rs/canvas';
import { annexQFixture,buildAnnexQFixture,expectations,width,height } from './pdf-annex-q-fixture.mjs';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-annex-q');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const imported=(pkg,path)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',path)));
const runtime=file=>imported('growth.document.pdf','engine/pdfRuntime/'+file);
const { parsePdfDocumentModel }=await runtime('document/pdfDocumentModel.js');
const { createPdfPreviewDocumentSource }=await runtime('pdfEngine.js');
const { createPdf2DocumentSession }=await runtime('editing/pdfDocumentSession.js');
const { inspectSelectedPdfProfile }=await runtime('document/pdfSelectedProfileInspection.js');
const { renderPdfPageToCanvas }=await imported('document','canvas/pdfCanvasDevice.js');
const env={requireById:id=>id==='mokrew.trait.environment.filesystem'?{existsSync,readFileSync}:undefined};
const acceptable=(actual,chosen)=>actual[3]===255 && chosen.every((value,index)=>Math.abs(value-actual[index])<=12);

async function verify(name,bytes,phase) {
  const pageModel=parsePdfDocumentModel(bytes);
  const report=await inspectSelectedPdfProfile(pageModel,'PDF/A-4');
  assert.deepEqual(report.transparencyPages.map(({containsTransparency,reasons})=>[containsTransparency,reasons]),
    expectations.map(([qualifies,reasons])=>[qualifies,reasons]));
  assert.deepEqual(report.checks.find(({code})=>code==='pdfa4-transparency-blending-space'),{
    code:'pdfa4-transparency-blending-space',passed:false,objects:['2','4','5','6','7','8','9','10'],
  });
  const reader=createPdfPreviewDocumentSource(name,bytes,{environmentBonds:env});
  const projection=await reader.createPreviewSnapshot((_,id)=>id);
  const compare=join(output,`pdf-75-${phase}-poppler`);
  execFileSync('pdftoppm',['-png','-r','72',name,compare]);
  const images=[];
  for (const [index,page] of projection.pages.entries()) {
    for(const image of page.images){
      const asset=await reader.readImageResourceBuffer(image.resourceId);
      image.imageUrl='data:'+asset.mimeType+';base64,'+asset.buffer.toString('base64');
    }
    const canvas=createCanvas(width,height);
    await renderPdfPageToCanvas({canvas,page,renderResources:projection.renderResources,scale:1,
      browserRuntime:{window:{Image},document:{createElement:()=>createCanvas(1,1)}}});
    const image=canvas.toBuffer('image/png');
    const number=String(index+1).padStart(2,'0');
    writeFileSync(join(output,`pdf-75-${phase}-echo-${number}.png`),image);
    const expected=expectations[index][2];
    const echo=canvas.getContext('2d').getImageData(109,80,1,1).data;
    assert.ok(acceptable(echo,expected),`${phase} Echo page ${number}: ${echo}, expected ${expected}`);
    const second=createCanvas(width,height);
    const context=second.getContext('2d');
    context.drawImage(await loadImage(compare+'-'+number+'.png'),0,0);
    const reference=context.getImageData(109,80,1,1).data;
    // Some independent viewers ignore the new PDF 2.0 annotation /BM field.
    const independent=index===7 ? [expected,[66,127,191]] : [expected];
    assert.ok(independent.some(color=>acceptable(reference,color)),`${phase} Poppler page ${number}: ${reference}, expected ${independent}`);
    images.push({image,echo:[...echo],reference:[...reference]});
  }
  return {report,images};
}

test('Annex Q separates active transparency from unused resources and reads every annotation appearance after native save',async()=>{
  mkdirSync(output,{recursive:true});
  const file=join(fixtures,annexQFixture);
  const original=readFileSync(file);
  assert.deepEqual(original,buildAnnexQFixture());
  const before=await verify(file,original,'original');
  const session=createPdf2DocumentSession(file,original);
  assert.equal(session.apply({kind:'pdf.appendText',pageNumber:1,x:24,y:17,fontSize:7,text:'Annex Q original witness'}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const reopened=join(output,'pdf-75-native-annex-q-saved-reopened.pdf');
  writeFileSync(reopened,saved);
  const after=await verify(reopened,saved,'reopened');
  assert.deepEqual(after.report.transparencyPages,before.report.transparencyPages);
  assert.deepEqual(after.images.slice(1),before.images.slice(1));
});
