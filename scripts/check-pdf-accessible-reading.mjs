import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { accessibleFixture,buildAccessibleFixture,fieldName,savedFieldName,width,height,probes } from './pdf-accessible-reading-fixture.mjs';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-accessible-reading');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const module=(pkg,path)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',path)));
const runtime=name=>module('growth.document.pdf','engine/pdfRuntime/'+name);
const { createPdfPreviewDocumentSource }=await runtime('pdfEngine.js');
const { createPdf2DocumentSession }=await runtime('editing/pdfDocumentSession.js');
const { parsePdfDocumentModel }=await runtime('document/pdfDocumentModel.js');
const { renderPdfPageToCanvas }=await module('document','canvas/pdfCanvasDevice.js');
const environmentBonds={requireById:id=>id==='mokrew.trait.environment.filesystem' ? {existsSync,readFileSync} : undefined};
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});

async function render(file,view,phase) {
  const canvas=createCanvas(width,height);
  await renderPdfPageToCanvas({canvas,page:view.pages[0],renderResources:view.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
  const png=canvas.toBuffer('image/png');
  writeFileSync(join(output,`pdf-67-${phase}-echo.png`),png);
  const reference=join(output,`pdf-67-${phase}-poppler`);
  execFileSync('pdftoppm',['-r','72','-png','-singlefile',file,reference]);
  const poppler=createCanvas(width,height);
  poppler.getContext('2d').drawImage(await loadImage(reference+'.png'),0,0);
  for(const rendered of [canvas,poppler]) for(const [x,y,expected] of probes) {
    const actual=rendered.getContext('2d').getImageData(x,height-y,1,1).data;
    assert.ok(actual[3]===255 && expected.every((channel,index)=>Math.abs(channel-actual[index])<=9),`${phase} ${x},${y} ${actual}`);
  }
  return png;
}

async function inspect(file,bytes,expectedLabel) {
  const model=createPdfPreviewDocumentSource(file,bytes,{environmentBonds});
  const view=await model.createPreviewSnapshot(()=>undefined);
  const [page,blank]=view.pages;
  const nodes=new Map(view.logicalStructure.elements.map(item=>[item.id,item]));
  assert.deepEqual(page.readingOrder,{source:'structure',confidence:'partial'});
  assert.deepEqual(page.textItems.filter(item=>item.structureElementId).map(item=>[item.text,nodes.get(item.structureElementId).effectiveRole.role]),[
    ['Harbor shipment','H1'],['1.','Lbl'],['Inspect arrival manifest','LBody'],['2.','Lbl'],['Weigh verified cargo','LBody'],
    ['Batch','TH'],['Recorded mass','TH'],['Berth 12','TD'],['940 kg','TD'],
  ]);
  assert.deepEqual(blank.readingOrder,{source:'geometry',confidence:'high'});
  assert.deepEqual(blank.textItems,[]);
  assert.equal(nodes.get('struct:22:0').attributes[0].values.Headers[0],nodes.get('struct:19:0').structureId);
  const field=view.formFields.find(item=>item.alternateName===expectedLabel);
  assert.equal(field.value,'RUN-67');
  assert.equal(field.widgets[0].pageNumber,1);
  return {view,field};
}

test('Authored reading roles, table associations and named fields persist through native AST save and real raster reopen',async()=>{
  mkdirSync(output,{recursive:true});
  const file=join(fixtures,accessibleFixture);
  const bytes=readFileSync(file);
  assert.deepEqual(bytes,buildAccessibleFixture());
  const before=await inspect(file,bytes,fieldName);
  const first=await render(file,before.view,'before');
  const session=createPdf2DocumentSession(file,bytes,{environmentBonds});
  assert.equal(session.apply({kind:'pdf.updateFormField',fieldId:before.field.id,alternateName:savedFieldName}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const revised=join(output,'pdf-67-native-field-saved-reopened.pdf');
  writeFileSync(revised,saved);
  const after=await inspect(revised,saved,savedFieldName);
  assert.deepEqual(after.view.logicalStructure,before.view.logicalStructure);
  const old=parsePdfDocumentModel(bytes), current=parsePdfDocumentModel(saved);
  for(const number of [4,6,7,16,19,22,25,26,27,29]) assert.deepEqual(current.resolve(ref(number)),old.resolve(ref(number)));
  assert.deepEqual(await render(revised,after.view,'reopened'),first);
});
